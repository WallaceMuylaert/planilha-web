import { chave, type Aba, type Celula, type Estilo, type Intervalo, type Planilha } from "./model";
import { Historico, alternarEstilo, celulasDoIntervalo, comandoCelulas, desmesclar, estiloDerivado, excluirColunas, excluirLinhas, inserirColunas, inserirLinhas, mesclar, mudancaEstilo, mudancaLimpar, mudancaTexto, mudancasBordas, mudancasOrdenar, mudancasPreencher, ocultarReexibir, type AjusteEstilo, type Comando, type Mudanca } from "./edicao";
import { escreverXlsx } from "./escrever";
import { deTSV, paraTSV } from "./colar";
import { expandirMesclagens, intervaloEntre, moverSeta, regiaoAtual, semCabecalho, type Posicao, type Tecla } from "./selecao";
import { PT_BR, formatarValor, formatoEhData } from "./numfmt";
import { criarCarregando, type Carregando, type OpcoesCarregando } from "./carregando";
import { copiarTexto } from "./clipboard";
import { criarFaixa, type AcoesEdicao, type EstadoEdicao, type Faixa } from "./faixa";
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
  /** Permite editar células (digitar, formatar, desfazer, colar, salvar). Padrão: não — só visualiza. */
  editavel?: boolean;
  /** Chamado depois de qualquer alteração feita pela pessoa. */
  aoAlterar?: () => void;
  /** Chamado ao salvar com os bytes do .xlsx. Sem isso, o navegador baixa o arquivo. */
  aoSalvar?: (bytes: Uint8Array, nome: string) => void;
  /** Nome do arquivo ao baixar. Padrão: "planilha.xlsx". */
  nomeDoArquivo?: string;
}

const LARG_CAB_PADRAO = 46;
const ALT_CAB_PADRAO = 24;
const PX = 96 / 72;
/** Teto de linhas/colunas desenhadas na rolagem (o navegador limita a altura de uma área rolável). */
const LIM_LINHAS = 100_000;
const LIM_COLUNAS = 1_000;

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
  /** Ponta móvel da seleção (a outra é #sel, a célula ativa). */
  #foco: { l: number; c: number } | null = null;
  #selecionando = false;
  readonly #historico = new Historico();
  readonly #editor: HTMLInputElement;
  #editando: { l: number; c: number; inicial: string } | null = null;
  #cancelando = false;
  readonly #area: HTMLDivElement;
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
    this.#area = area;
    this.#rolagem.tabIndex = 0;
    this.#rolagem.style.outline = "none";
    this.#editor = document.createElement("input");
    Object.assign(this.#editor.style, { position: "absolute", display: "none", boxSizing: "border-box", border: `2px solid ${v("selecao")}`, padding: "0 3px", margin: "0", outline: "none", background: v("fundo"), color: v("barraTexto"), zIndex: "5" });
    this.#editor.addEventListener("keydown", (e) => this.#teclarEditor(e));
    this.#editor.addEventListener("blur", () => this.#confirmarEdicao());
    area.append(this.#canvas, this.#rolagem, this.#editor);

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
          ...(opcoes.editavel ? { edicao: this.#acoesDeEdicao() } : {}),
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
    this.#rolagem.addEventListener("keydown", (e) => this.#teclar(e));
    this.#rolagem.addEventListener("copy", (e) => this.#aoCopiar(e, false));
    this.#rolagem.addEventListener("cut", (e) => this.#aoCopiar(e, true));
    this.#rolagem.addEventListener("paste", (e) => this.#aoColar(e));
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
    this.#historico.limpar();
    this.#editando = null;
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
    this.#cancelarEdicao();
    this.#sel = null;
    this.#foco = null;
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
    const nl = Math.min(LIM_LINHAS, Math.max(aba.linhas + 20, 60, (this.#foco?.l ?? 0) + 20, (this.#sel?.l ?? 0) + 20));
    const nc = Math.min(LIM_COLUNAS, Math.max(aba.colunas + 5, 26, (this.#foco?.c ?? 0) + 5, (this.#sel?.c ?? 0) + 5));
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
    if (this.#selecionando) {
      const alvo = this.#alvo(e, true);
      if (alvo && this.#sel) {
        const nf = alvo.zona === "coluna" ? { l: LIM_LINHAS - 1, c: alvo.c } : alvo.zona === "linha" ? { l: alvo.l, c: LIM_COLUNAS - 1 } : { l: alvo.l, c: alvo.c };
        if (!this.#foco || nf.l !== this.#foco.l || nf.c !== this.#foco.c) {
          this.#foco = nf;
          this.#aoMudarSelecao();
        }
      }
      return;
    }
    const d = this.#divisaSob(e);
    this.#rolagem.style.cursor = d ? (d.tipo === "col" ? "col-resize" : "row-resize") : "default";
  }

  #soltar(e: PointerEvent): void {
    if (this.#selecionando) {
      this.#selecionando = false;
      if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
      return;
    }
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

  /** Copia a seleção (texto separado por tabulações, como o Excel). */
  async copiarSelecao(): Promise<void> {
    const texto = this.#textoDaSelecao();
    if (texto === null) return;
    try {
      await copiarTexto(texto);
    } catch {
      /* sem permissão para copiar: nada a fazer */
    }
  }

  /** Seleção limitada à área usada (selecionar uma coluna inteira não gera 100 mil linhas de texto). */
  #intervaloUtil(): Intervalo | null {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!aba || !r) return null;
    return { ...r, l2: r.l2 >= LIM_LINHAS - 1 ? Math.max(aba.linhas - 1, r.l1) : r.l2, c2: r.c2 >= LIM_COLUNAS - 1 ? Math.max(aba.colunas - 1, r.c1) : r.c2 };
  }

  #textoDaSelecao(): string | null {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    return aba && r ? paraTSV(aba, r) : null;
  }

  // ------------------------------------------------------------ edição

  get #regiao() {
    return this.#opcoes.regiao ?? PT_BR;
  }

  /** A planilha em memória (com as edições). */
  get planilha(): Planilha | null {
    return this.#planilha;
  }

  /** Célula ativa e o intervalo selecionado (0-based), ou null se nada está selecionado. */
  get selecao(): { ativa: Posicao; intervalo: Intervalo } | null {
    const r = this.#intervalo;
    return r && this.#sel ? { ativa: { ...this.#sel }, intervalo: r } : null;
  }

  get podeDesfazer(): boolean {
    return this.#historico.podeDesfazer;
  }

  get podeRefazer(): boolean {
    return this.#historico.podeRefazer;
  }

  /** Aplica um comando, registra no histórico e redesenha. */
  #executar(c: Comando): void {
    this.#historico.executar(c);
    this.#aposMudanca();
  }

  #aposMudanca(): void {
    const aba = this.#aba;
    if (aba) this.#montarGeometria(aba);
    this.#atualizarBarra();
    this.#agendar();
    this.#opcoes.aoAlterar?.();
  }

  #aplicar(rotulo: string, mudancas: Mudanca[]): void {
    if (mudancas.length) this.#executar(comandoCelulas(rotulo, mudancas));
  }

  desfazer(): void {
    if (!this.#opcoes.editavel) return;
    this.#cancelarEdicao();
    if (this.#historico.desfazer()) this.#aposMudanca();
  }

  refazer(): void {
    if (!this.#opcoes.editavel) return;
    this.#cancelarEdicao();
    if (this.#historico.refazer()) this.#aposMudanca();
  }

  /** Escreve na célula como se tivesse sido digitado (aceita número, data, porcentagem, texto e "=fórmula"). */
  definirCelula(l: number, c: number, texto: string): void {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!this.#opcoes.editavel || !aba || !p) return;
    this.#aplicar("Editar célula", [mudancaTexto(p, aba, l, c, texto, this.#regiao)]);
  }

  #formatar(ajuste: AjusteEstilo): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    if (!this.#opcoes.editavel || !aba || !p || !r) return;
    this.#aplicar("Formatar", celulasDoIntervalo(r).map(([l, c]) => mudancaEstilo(p, aba, l, c, ajuste, this.#regiao)));
  }

  #alternar(campo: "negrito" | "italico" | "sublinhado" | "tachado"): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    if (!this.#opcoes.editavel || !aba || !p || !r) return;
    this.#aplicar("Formatar", alternarEstilo(p, aba, r, campo, this.#regiao));
  }

  #limparSelecao(): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!this.#opcoes.editavel || !aba || !r) return;
    this.#aplicar("Limpar", celulasDoIntervalo(r).filter(([l, c]) => aba.celulas.get(chave(l, c))?.valor != null || aba.celulas.get(chave(l, c))?.formula !== undefined).map(([l, c]) => mudancaLimpar(aba, l, c)));
  }

  #ordenar(crescente: boolean): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    const ativa = this.#sel;
    if (!this.#opcoes.editavel || !aba || !r || !ativa) return;
    const unica = r.l1 === r.l2 && r.c1 === r.c2;
    const area = unica ? semCabecalho(aba, regiaoAtual(aba, ativa), ativa.c) : r;
    this.#aplicar("Classificar", mudancasOrdenar(aba, area, ativa.c, crescente));
  }

  #preencher(sentido: "baixo" | "direita"): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!this.#opcoes.editavel || !aba || !r) return;
    this.#aplicar("Preencher", mudancasPreencher(aba, r, sentido));
  }

  #mesclarOuDesfazer(): void {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!this.#opcoes.editavel || !aba || !r) return;
    const jaMesclada = aba.mesclagens.some((m) => m.l1 <= r.l2 && m.l2 >= r.l1 && m.c1 <= r.c2 && m.c2 >= r.c1);
    if (jaMesclada) this.#executar(desmesclar(aba, r));
    else if (r.l1 !== r.l2 || r.c1 !== r.c2) this.#executar(mesclar(aba, r));
  }

  #estrutura(acao: "inserirLinha" | "excluirLinha" | "inserirColuna" | "excluirColuna"): void {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!this.#opcoes.editavel || !aba || !r) return;
    const nl = r.l2 - r.l1 + 1;
    const nc = r.c2 - r.c1 + 1;
    if (acao === "inserirLinha") this.#executar(inserirLinhas(aba, r.l1, Math.min(nl, 1000)));
    else if (acao === "excluirLinha") this.#executar(excluirLinhas(aba, r.l1, Math.min(nl, 1000)));
    else if (acao === "inserirColuna") this.#executar(inserirColunas(aba, r.c1, Math.min(nc, 100)));
    else this.#executar(excluirColunas(aba, r.c1, Math.min(nc, 100)));
  }

  /** Gera os bytes de um .xlsx com o estado atual. */
  exportar(): Uint8Array {
    if (!this.#planilha) throw new Error("Nenhuma planilha aberta.");
    this.#confirmarEdicao();
    return escreverXlsx(this.#planilha);
  }

  /** Salva: chama `aoSalvar` (se houver) ou baixa o arquivo pelo navegador. */
  salvar(): void {
    if (!this.#planilha) return;
    const bytes = this.exportar();
    const nome = this.#opcoes.nomeDoArquivo ?? "planilha.xlsx";
    if (this.#opcoes.aoSalvar) {
      this.#opcoes.aoSalvar(bytes, nome);
      return;
    }
    const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    const a = document.createElement("a");
    a.href = url;
    a.download = nome;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  #acoesDeEdicao(): AcoesEdicao {
    return {
      desfazer: () => this.desfazer(),
      refazer: () => this.refazer(),
      salvar: () => this.salvar(),
      alternar: (campo) => this.#alternar(campo),
      tamanho: (n) => this.#formatar({ tamanho: n }),
      corFonte: (c) => this.#formatar({ cor: c, corAutomatica: false }),
      corFundo: (c) => this.#formatar({ fundo: c }),
      alinharH: (h) => this.#formatar({ alinhamentoH: h }),
      quebra: () => this.#formatar({ quebra: !this.#estiloAtivo()?.quebra }),
      formato: (cod) => this.#formatar({ formato: cod }),
      mesclar: () => this.#mesclarOuDesfazer(),
      bordas: (t) => {
        const aba = this.#aba;
        const p = this.#planilha;
        const r = this.#intervaloUtil();
        if (aba && p && r) this.#aplicar("Bordas", mudancasBordas(p, aba, r, t, this.#regiao));
      },
      estrutura: (a) => this.#estrutura(a),
      limpar: () => this.#limparSelecao(),
      ordenar: (cresc) => this.#ordenar(cresc),
      preencher: (sentido) => this.#preencher(sentido),
      ocultar: (eixo, ocultar) => {
        const aba = this.#aba;
        const r = this.#intervalo;
        if (!aba || !r) return;
        this.#executar(ocultarReexibir(aba, eixo, eixo === "linhas" ? r.l1 : r.c1, eixo === "linhas" ? Math.min(r.l2, aba.linhas + 100) : Math.min(r.c2, aba.colunas + 100), ocultar));
      },
      devolverFoco: () => this.#rolagem.focus({ preventScroll: true }),
    };
  }

  #estiloAtivo(): Estilo | undefined {
    const aba = this.#aba;
    if (!aba || !this.#sel || !this.#planilha) return undefined;
    return this.#planilha.estilos[aba.celulas.get(chave(this.#sel.l, this.#sel.c))?.estilo ?? 0];
  }

  #estadoDeEdicao(): EstadoEdicao {
    const e = this.#estiloAtivo();
    const aba = this.#aba;
    const r = this.#intervalo;
    return {
      podeDesfazer: this.#historico.podeDesfazer,
      podeRefazer: this.#historico.podeRefazer,
      negrito: !!e?.negrito,
      italico: !!e?.italico,
      sublinhado: !!e?.sublinhado,
      tachado: !!e?.tachado,
      tamanho: e?.tamanho ?? 11,
      alinhamentoH: e?.alinhamentoH ?? "general",
      quebra: !!e?.quebra,
      formato: e?.formato ?? "General",
      mesclada: !!aba && !!r && aba.mesclagens.some((m) => m.l1 <= r.l2 && m.l2 >= r.l1 && m.c1 <= r.c2 && m.c2 >= r.c1),
      corFonte: e && !e.corAutomatica ? e.cor : "#000000",
      corFundo: e?.fundo ?? "#ffffff",
    };
  }

  // ---- teclado

  #moverDe(p: Posicao, tecla: Tecla, ctrl: boolean, unir: boolean): Posicao {
    const aba = this.#aba!;
    const m = aba.mesclagens.find((mm) => p.l >= mm.l1 && p.l <= mm.l2 && p.c >= mm.c1 && p.c <= mm.c2);
    let de = p;
    if (m && unir) de = tecla === "ArrowDown" ? { l: m.l2, c: p.c } : tecla === "ArrowRight" ? { l: p.l, c: m.c2 } : { l: m.l1, c: m.c1 };
    let n = moverSeta(aba, de, tecla, ctrl);
    n = { l: Math.min(n.l, LIM_LINHAS - 1), c: Math.min(n.c, LIM_COLUNAS - 1) };
    const m2 = unir ? aba.mesclagens.find((mm) => n.l >= mm.l1 && n.l <= mm.l2 && n.c >= mm.c1 && n.c <= mm.c2) : undefined;
    return m2 ? { l: m2.l1, c: m2.c1 } : n;
  }

  #irPara(p: Posicao, estender: boolean): void {
    const aba = this.#aba;
    if (!aba) return;
    const n = { l: Math.max(0, Math.min(p.l, LIM_LINHAS - 1)), c: Math.max(0, Math.min(p.c, LIM_COLUNAS - 1)) };
    if (estender && this.#sel) this.#foco = n;
    else {
      const m = aba.mesclagens.find((mm) => n.l >= mm.l1 && n.l <= mm.l2 && n.c >= mm.c1 && n.c <= mm.c2);
      this.#sel = m ? { l: m.l1, c: m.c1 } : n;
      this.#foco = this.#sel;
    }
    this.#aoMudarSelecao();
  }

  #teclar(e: KeyboardEvent): void {
    const aba = this.#aba;
    if (!aba) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key;
    const ed = !!this.#opcoes.editavel;
    if (!this.#sel && ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight", "Home", "End", "PageUp", "PageDown", "Tab", "Enter"].includes(k)) {
      this.#sel = { l: 0, c: 0 };
      this.#foco = { l: 0, c: 0 };
      this.#aoMudarSelecao();
      e.preventDefault();
      return;
    }
    if (ctrl && !e.altKey) {
      const t = k.toLowerCase();
      if (t === "a") {
        this.#sel = { l: 0, c: 0 };
        this.#foco = { l: Math.max(0, aba.linhas - 1), c: Math.max(0, aba.colunas - 1) };
        this.#aoMudarSelecao();
        e.preventDefault();
        return;
      }
      if (ed && (t === "d" || t === "r")) {
        e.preventDefault();
        this.#preencher(t === "d" ? "baixo" : "direita");
        return;
      }
      if (ed && t === "s") {
        e.preventDefault();
        this.salvar();
        return;
      }
      if (ed && (t === "z" || t === "y")) {
        e.preventDefault();
        if (t === "y" || e.shiftKey) this.refazer();
        else this.desfazer();
        return;
      }
      if (ed && (t === "b" || t === "i" || t === "u")) {
        e.preventDefault();
        this.#alternar(t === "b" ? "negrito" : t === "i" ? "italico" : "sublinhado");
        return;
      }
    }
    if (k === "ArrowUp" || k === "ArrowDown" || k === "ArrowLeft" || k === "ArrowRight") {
      e.preventDefault();
      const base = e.shiftKey ? (this.#foco ?? this.#sel!) : this.#sel!;
      this.#irPara(this.#moverDe(base, k, ctrl, !e.shiftKey), e.shiftKey);
      return;
    }
    const ativa = this.#sel;
    if (!ativa) return;
    if (k === "Home") {
      e.preventDefault();
      this.#irPara(ctrl ? { l: 0, c: 0 } : { l: (this.#foco ?? ativa).l, c: 0 }, e.shiftKey);
    } else if (k === "End" && ctrl) {
      e.preventDefault();
      this.#irPara({ l: Math.max(0, aba.linhas - 1), c: Math.max(0, aba.colunas - 1) }, e.shiftKey);
    } else if (k === "PageDown" || k === "PageUp") {
      e.preventDefault();
      const passo = Math.max(1, Math.floor(this.#ch / aba.alturaPadrao) - 1);
      const f = e.shiftKey ? (this.#foco ?? ativa) : ativa;
      this.#irPara({ l: f.l + (k === "PageDown" ? passo : -passo), c: f.c }, e.shiftKey);
    } else if (k === "Enter" || k === "Tab") {
      e.preventDefault();
      const f = this.#foco && !e.shiftKey ? ativa : ativa;
      const r = k === "Enter" ? (e.shiftKey ? "ArrowUp" : "ArrowDown") : e.shiftKey ? "ArrowLeft" : "ArrowRight";
      this.#irPara(this.#moverDe(f, r, false, true), false);
    } else if (ed && k === "F2") {
      e.preventDefault();
      this.#iniciarEdicao();
    } else if (ed && (k === "Delete" || k === "Backspace")) {
      e.preventDefault();
      this.#limparSelecao();
    } else if (ed && k.length === 1 && !ctrl && !e.altKey) {
      e.preventDefault();
      this.#iniciarEdicao(k);
    }
  }

  // ---- editor de célula

  #textoParaEditar(l: number, c: number): string {
    const aba = this.#aba;
    const p = this.#planilha;
    const cel = aba?.celulas.get(chave(l, c));
    if (!cel || !p) return "";
    if (cel.formula !== undefined) return `=${cel.formula}`;
    const fmt = p.estilos[cel.estilo]?.formato ?? "General";
    const v = cel.valor;
    if (typeof v === "number") {
      if (formatoEhData(fmt)) return cel.texto;
      if (fmt.includes("%")) return `${String(Math.round(v * 1e10) / 1e8).replace(".", this.#regiao.decimal)}%`;
      return String(v).replace(".", this.#regiao.decimal);
    }
    if (typeof v === "boolean") return v ? "VERDADEIRO" : "FALSO";
    return v === null ? "" : String(v);
  }

  #iniciarEdicao(inicial?: string): void {
    const aba = this.#aba;
    if (!this.#opcoes.editavel || !aba || !this.#sel) return;
    const { l, c } = this.#sel;
    const base = this.#textoParaEditar(l, c);
    this.#editando = { l, c, inicial: inicial === undefined ? base : base };
    this.#editor.value = inicial ?? base;
    this.#editor.style.display = "block";
    this.#posicionarEditor();
    this.#garantirVisivel(l, c);
    this.#editor.focus();
    const n = this.#editor.value.length;
    this.#editor.setSelectionRange(n, n);
  }

  #posicionarEditor(): void {
    const e = this.#editando;
    const aba = this.#aba;
    if (!e || !aba) return;
    const { x, y } = this.#geo;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const sx = this.#rolagem.scrollLeft / this.#zoom;
    const sy = this.#rolagem.scrollTop / this.#zoom;
    const m = aba.mesclagens.find((mm) => mm.l1 === e.l && mm.c1 === e.c);
    const c2 = Math.min(m ? m.c2 : e.c, x.length - 2);
    const l2 = Math.min(m ? m.l2 : e.l, y.length - 2);
    const esq = this.#lc + x[e.c]! - (e.c < fc ? 0 : sx);
    const topo = this.#ac + y[e.l]! - (e.l < fr ? 0 : sy);
    const z = this.#zoom;
    const est = this.#estiloAtivo();
    const st = this.#editor.style;
    st.left = `${esq * z}px`;
    st.top = `${topo * z}px`;
    st.width = `${Math.max(x[c2 + 1]! - x[e.c]!, 80) * z}px`;
    st.height = `${(y[l2 + 1]! - y[e.l]!) * z}px`;
    st.font = `${(est?.tamanho ?? 11) * PX * z}px "${est?.fonte ?? "Calibri"}", Calibri, Arial, sans-serif`;
  }

  #teclarEditor(e: KeyboardEvent): void {
    const k = e.key;
    if (k === "Enter" || k === "Tab") {
      e.preventDefault();
      e.stopPropagation();
      const r = k === "Enter" ? (e.shiftKey ? "ArrowUp" : "ArrowDown") : e.shiftKey ? "ArrowLeft" : "ArrowRight";
      this.#confirmarEdicao(r);
    } else if (k === "Escape") {
      e.preventDefault();
      this.#cancelarEdicao();
      this.#rolagem.focus({ preventScroll: true });
    }
  }

  #confirmarEdicao(depois?: Tecla): void {
    const ed = this.#editando;
    const aba = this.#aba;
    const p = this.#planilha;
    if (!ed || !aba || !p || this.#cancelando) return;
    this.#editando = null;
    const texto = this.#editor.value;
    this.#editor.style.display = "none";
    if (texto !== ed.inicial) this.#aplicar("Editar célula", [mudancaTexto(p, aba, ed.l, ed.c, texto, this.#regiao)]);
    if (depois) {
      this.#rolagem.focus({ preventScroll: true });
      this.#irPara(this.#moverDe({ l: ed.l, c: ed.c }, depois, false, true), false);
    }
  }

  #cancelarEdicao(): void {
    if (!this.#editando) return;
    this.#cancelando = true;
    this.#editando = null;
    this.#editor.style.display = "none";
    this.#cancelando = false;
  }

  // ---- área de transferência

  #aoCopiar(e: ClipboardEvent, cortar: boolean): void {
    if (this.#editando) return;
    const texto = this.#textoDaSelecao();
    if (texto === null || !e.clipboardData) return;
    e.clipboardData.setData("text/plain", texto);
    e.preventDefault();
    if (cortar && this.#opcoes.editavel) this.#limparSelecao();
  }

  #aoColar(e: ClipboardEvent): void {
    if (!this.#opcoes.editavel || this.#editando) return;
    const t = e.clipboardData?.getData("text/plain") ?? "";
    if (t === "") return;
    e.preventDefault();
    this.colarTexto(t);
  }

  /** Cola texto (tabulação entre colunas, quebra de linha entre linhas) a partir da célula selecionada. */
  colarTexto(texto: string): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    if (!this.#opcoes.editavel || !aba || !p || !r) return;
    const m = deTSV(texto);
    if (m.length === 0) return;
    const mudancas: Mudanca[] = [];
    const unico = m.length === 1 && m[0]!.length === 1;
    const alvo = unico ? r : { l1: r.l1, c1: r.c1, l2: Math.min(r.l1 + m.length - 1, LIM_LINHAS - 1), c2: Math.min(r.c1 + Math.max(...m.map((x) => x.length)) - 1, LIM_COLUNAS - 1) };
    for (let l = alvo.l1; l <= alvo.l2; l++) {
      for (let c = alvo.c1; c <= alvo.c2; c++) {
        const linha = m[unico ? 0 : l - alvo.l1];
        const t = unico ? m[0]![0]! : linha?.[c - alvo.c1];
        if (t === undefined) continue;
        mudancas.push(mudancaTexto(p, aba, l, c, t, this.#regiao));
      }
    }
    this.#aplicar("Colar", mudancas);
    this.#sel = { l: alvo.l1, c: alvo.c1 };
    this.#foco = { l: alvo.l2, c: alvo.c2 };
    this.#aoMudarSelecao();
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
      edicao: this.#opcoes.editavel ? this.#estadoDeEdicao() : undefined,
    });
  }

  /** Duplo clique na divisa: ajusta ao conteúdo (como no Excel). */
  #duploClique(e: MouseEvent): void {
    const aba = this.#aba;
    const planilha = this.#planilha;
    const ctx = this.#canvas.getContext("2d");
    const d = this.#divisaSob(e as PointerEvent);
    if (!d && this.#opcoes.editavel && aba && this.#alvo(e as PointerEvent)?.zona === "celula") {
      this.#iniciarEdicao();
      return;
    }
    if (!d || !aba || !planilha || !ctx) return;
    this.#arraste = null;
    if (d.tipo === "col") this.#ajustarColuna(aba, planilha, ctx, d.indice);
    else this.#ajustarLinha(aba, planilha, ctx, d.indice);
    this.#montarGeometria(aba);
    this.#agendar();
  }

  /** O que está sob o ponteiro: célula, cabeçalho de coluna/linha ou o canto. `preso` mantém dentro da área (ao arrastar). */
  #alvo(e: PointerEvent, preso = false): { l: number; c: number; zona: "celula" | "coluna" | "linha" | "canto" } | null {
    const aba = this.#aba;
    if (!aba) return null;
    const r = this.#rolagem.getBoundingClientRect();
    let px = (e.clientX - r.left) / this.#zoom;
    let py = (e.clientY - r.top) / this.#zoom;
    if (preso) {
      px = Math.min(Math.max(px, this.#lc), this.#cw - 1);
      py = Math.min(Math.max(py, this.#ac), this.#ch - 1);
    } else if (px < 0 || py < 0 || px > this.#cw || py > this.#ch) return null;
    const { x, y } = this.#geo;
    const sx = this.#rolagem.scrollLeft / this.#zoom;
    const sy = this.#rolagem.scrollTop / this.#zoom;
    const fc = aba.congelarColunas;
    const fr = aba.congelarLinhas;
    const gx = Math.max(0, px - this.#lc);
    const gy = Math.max(0, py - this.#ac);
    const c = gx < x[fc]! ? buscar(x, gx) : buscar(x, gx + sx);
    const l = gy < y[fr]! ? buscar(y, gy) : buscar(y, gy + sy);
    if (px < this.#lc && py < this.#ac) return { l: 0, c: 0, zona: "canto" };
    if (py < this.#ac) return { l: 0, c, zona: "coluna" };
    if (px < this.#lc) return { l, c: 0, zona: "linha" };
    return { l, c, zona: "celula" };
  }

  #clicar(e: PointerEvent): void {
    const aba = this.#aba;
    const alvo = this.#alvo(e);
    if (!aba || !alvo) return;
    this.#confirmarEdicao();
    this.#rolagem.focus({ preventScroll: true });
    let nova: Posicao;
    let foco: Posicao;
    if (alvo.zona === "canto") {
      nova = { l: 0, c: 0 };
      foco = { l: Math.max(0, aba.linhas - 1), c: Math.max(0, aba.colunas - 1) };
    } else if (alvo.zona === "coluna") {
      nova = { l: 0, c: alvo.c };
      foco = { l: LIM_LINHAS - 1, c: alvo.c };
    } else if (alvo.zona === "linha") {
      nova = { l: alvo.l, c: 0 };
      foco = { l: alvo.l, c: LIM_COLUNAS - 1 };
    } else {
      // Dentro de uma mesclagem, a seleção vai para a célula de origem.
      const m = aba.mesclagens.find((mm) => alvo.l >= mm.l1 && alvo.l <= mm.l2 && alvo.c >= mm.c1 && alvo.c <= mm.c2);
      nova = m ? { l: m.l1, c: m.c1 } : { l: alvo.l, c: alvo.c };
      foco = nova;
    }
    if (e.shiftKey && this.#sel && alvo.zona === "celula") this.#foco = alvo.l === nova.l && alvo.c === nova.c ? nova : { l: alvo.l, c: alvo.c };
    else {
      this.#sel = nova;
      this.#foco = foco;
    }
    this.#selecionando = e.button === 0;
    if (this.#selecionando) this.#rolagem.setPointerCapture(e.pointerId);
    this.#aoMudarSelecao();
  }

  /** Seleção atual como intervalo (já ampliado para conter mesclagens por inteiro). */
  get #intervalo(): Intervalo | null {
    const aba = this.#aba;
    if (!aba || !this.#sel) return null;
    return expandirMesclagens(aba, intervaloEntre(this.#sel, this.#foco ?? this.#sel));
  }

  #aoMudarSelecao(): void {
    const aba = this.#aba;
    if (aba) {
      const { x, y } = this.#geo;
      const f = this.#foco ?? this.#sel;
      if (f && (f.l + 5 >= y.length - 1 || f.c + 3 >= x.length - 1)) this.#montarGeometria(aba);
      if (f) this.#garantirVisivel(f.l, f.c);
    }
    this.#atualizarBarra();
    this.#agendar();
  }

  /** Rola a tela para a célula aparecer (respeitando os painéis congelados). */
  #garantirVisivel(l: number, c: number): void {
    const aba = this.#aba;
    if (!aba) return;
    const { x, y } = this.#geo;
    const z = this.#zoom;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const ci = Math.min(c, x.length - 2);
    const li = Math.min(l, y.length - 2);
    if (ci >= fc) {
      let sx = this.#rolagem.scrollLeft / z;
      if (sx > x[ci]! - x[fc]!) sx = x[ci]! - x[fc]!;
      else if (sx < this.#lc + x[ci + 1]! - this.#cw) sx = this.#lc + x[ci + 1]! - this.#cw;
      this.#rolagem.scrollLeft = Math.max(0, sx * z);
    }
    if (li >= fr) {
      let sy = this.#rolagem.scrollTop / z;
      if (sy > y[li]! - y[fr]!) sy = y[li]! - y[fr]!;
      else if (sy < this.#ac + y[li + 1]! - this.#ch) sy = this.#ac + y[li + 1]! - this.#ch;
      this.#rolagem.scrollTop = Math.max(0, sy * z);
    }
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
    this.#conteudo.textContent = cel ? (cel.formula !== undefined ? `=${cel.formula}` : cel.valor === null ? "" : String(cel.valor)) : "";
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
    const sel = this.#intervalo;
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
      const ativo = !!sel && c >= sel.c1 && c <= sel.c2;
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
      const ativo = !!sel && l >= sel.l1 && l <= sel.l2;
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
    const r = this.#intervalo;
    if (!r || !this.#sel) return;
    const { x, y } = this.#geo;
    const nc = x.length - 1;
    const nl = y.length - 1;
    const c2 = Math.min(r.c2, nc - 1);
    const l2 = Math.min(r.l2, nl - 1);
    const ativo = this.#sel;
    const m = aba.mesclagens.find((mm) => mm.l1 === ativo.l && mm.c1 === ativo.c);
    const ac = Math.min(m ? m.c2 : ativo.c, nc - 1);
    const al = Math.min(m ? m.l2 : ativo.l, nl - 1);
    const rx = fx(r.c1);
    const ry = fy(r.l1);
    const rw = x[c2 + 1]! - x[r.c1]!;
    const rh = y[l2 + 1]! - y[r.l1]!;
    const multipla = r.c2 > ativo.c || r.l2 > ativo.l || r.c1 < ativo.c || r.l1 < ativo.l ? !(m && r.l1 === m.l1 && r.c1 === m.c1 && r.l2 === m.l2 && r.c2 === m.c2) : false;
    ctx.save();
    ctx.beginPath();
    ctx.rect(this.#lc, this.#ac, this.#cw, this.#ch);
    ctx.clip();
    if (multipla) {
      ctx.globalAlpha = 0.14;
      ctx.fillStyle = this.#t.selecao;
      ctx.beginPath();
      ctx.rect(rx, ry, rw, rh);
      ctx.rect(fx(ativo.c), fy(ativo.l), x[ac + 1]! - x[ativo.c]!, y[al + 1]! - y[ativo.l]!);
      ctx.fill("evenodd");
      ctx.globalAlpha = 1;
      ctx.strokeStyle = this.#t.selecao;
      ctx.lineWidth = 1;
      ctx.strokeRect(rx + 0.5, ry + 0.5, rw, rh);
    }
    ctx.strokeStyle = this.#t.selecao;
    ctx.lineWidth = 2;
    ctx.strokeRect(fx(ativo.c) + 0.5, fy(ativo.l) + 0.5, x[ac + 1]! - x[ativo.c]!, y[al + 1]! - y[ativo.l]!);
    ctx.restore();
    this.#posicionarEditor();
  }
}
