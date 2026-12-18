import { chave, type Aba, type Celula, type Estilo, type Flutuante, type Grafico, type Imagem, type RegraCondicional, type Intervalo, type Validacao, type Tabela, type EstiloCondicional, type Comentario, type Link, type TipoGrafico, type Planilha } from "./model";
import { ajusteDoEstiloPronto } from "./estilosPadrao";
import { comandoAgrupar, comandoAlternarGrupo, comandoDesagrupar, comandoMostrarNivel, grupoDoResumo, nivelDe, nivelMaximo, recolhido } from "./grupos";
import { MARGENS_PRONTAS, PAPEIS, PAPEL_PADRAO, POLEGADA_EM_CM, type Papel } from "./papel";
import { interpretar, mudancasOrdenarPor, type NivelOrdem, mudancaRemover, mudancasAutoSoma, mudancasLimparFormato, Historico, alternarEstilo, celulasDoIntervalo, comandoCelulas, desmesclar, estiloDerivado, excluirColunas, excluirLinhas, inserirColunas, inserirLinhas, mesclar, mudancaEstilo, mudancaLimpar, mudancaTexto, mudancasBordas, mudancasOrdenar, mudancasPreencher, mudancasColar, copiarCelulas, type CopiaInterna, type ModoDeColar, ocultarReexibir, type AjusteEstilo, type Comando, type Mudanca } from "./edicao";
import { escreverXlsx } from "./escrever";
import { formulaDeTela, formulaParaTela, recalcular } from "./formulas";
import { deTSV, paraTSV } from "./colar";
import { pareceCabecalho, expandirMesclagens, intervaloEntre, moverSeta, regiaoAtual, semCabecalho, type Posicao, type Tecla } from "./selecao";
import { carregarFonte, fontesDoComputador, permissaoDeFontesConcedida, pilhaDeFonte, podeLerFontesDoComputador } from "./fontes";
import { dividirCabecalho, juntarCabecalho, type PartesDoTexto } from "./cabecalho";
import { acharNome, comandoDefinirNome, comandoExcluirNome, comandoRenomearNome, erroDeRenomear, destinoDoNome, erroDoNomeDefinido, refDoIntervalo } from "./nomes";
import { abasVisiveis, comandoOcultarAba, abaVazia, comandoDuplicarAba, comandoExcluirAba, comandoMoverAba, comandoNovaAba, comandoRenomearAba, erroDoNome, nomeLivre } from "./abas";
import { areaDaAlca, mudancasAutoPreencher, type Sentido } from "./autopreencher";
import { aplicarFiltro, mostrarTudo, valoresDaColuna } from "./filtro";
import { localizar, mudancasSubstituir, type OpcoesBusca, type Posicionada } from "./localizar";
import { formatoDeGravacao } from "./arquivo";
import { lerEmSegundoPlano } from "./segundoPlano";
import { escreverCsv } from "./csv";
import { destinoLocal, urlSegura } from "./notas";
import { htmlDeImpressao, type ObjetoImpresso } from "./impressao";
import { efeitoDaTabela, nomeDeTabelaLivre, tabelaEm } from "./tabela";
import { mensagemDeErro, opcoesDaLista, validacaoDaCelula, valorValido } from "./validacao";
import { criarAvaliador, type Avaliador, type Efeito } from "./condicional";
import { PERGUNTAS, regraRapida, type TipoRapido } from "./regrasRapidas";
import { ancoraDePosicao, dadosDoGrafico, desenharGrafico, graficoDaSelecao, posicaoAbsoluta } from "./grafico";
import { PT_BR, ajustarCasasDecimais, formatarValor, formatoEhData } from "./numfmt";
import { criarCarregando, type Carregando, type OpcoesCarregando } from "./carregando";
import { copiarTexto } from "./clipboard";
import { criarFaixa, TAMANHOS_DA_FAIXA, type AcaoTabela, type EstadoTabela, type AcoesEdicao, type EstadoEdicao, type Faixa } from "./faixa";
import { aplicarVariaveis, corContraste, legivelNoFundo, resolverTema, TEMAS, v, type NomeTema, type OpcaoTema, type Tema } from "./tema";
import { quebrarTexto, textoDeNumero } from "./texto";
import { limitarZoom, proximoZoom } from "./zoom";
import { divisaProxima, larguraIdeal, tamanhoArrastado } from "./redimensionar";
import { indiceParaColuna, lerReferencia, lerXlsx, type OpcoesLeitura } from "./xlsx";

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
  /** Baixar do Google Fonts as gratuitas que faltarem (e as equivalentes das do Office). Ligado por padrão. */
  fontesDaWeb?: boolean;
  /** Chamado depois de qualquer alteração feita pela pessoa. */
  aoAlterar?: () => void;
  /** Chamado ao salvar com os bytes do .xlsx. Sem isso, o navegador baixa o arquivo. */
  aoSalvar?: (bytes: Uint8Array, nome: string) => void;
  /** Nome do arquivo ao baixar. Padrão: "planilha.xlsx". */
  nomeDoArquivo?: string;
  /** Nome gravado como autor das notas novas. */
  autor?: string;
  /** Chamado ao abrir um link externo (padrão: nova aba do navegador). Só recebe http(s), mailto e tel. */
  aoAbrirLink?: (url: string) => void;
}

const LARG_CAB_PADRAO = 46;
/** Lado do quadradinho de + e − do resumo de um grupo. */
const SINAL = 10;
const ALT_CAB_PADRAO = 24;
const PX = 96 / 72;
/** Teto de linhas/colunas desenhadas na rolagem (o navegador limita a altura de uma área rolável). */
type ModoGrafico = "mover" | "n" | "s" | "e" | "w" | "ne" | "nw" | "se" | "sw";
interface ArrasteGrafico {
  g: Flutuante;
  modo: ModoGrafico;
  cx: number;
  cy: number;
  orig: { x: number; y: number; w: number; h: number };
  antes: { l: number; c: number; dx: number; dy: number; largura: number; altura: number };
}
/** Imagens ficam por baixo, gráficos por cima. */
const objetosDe = (aba: Aba): Flutuante[] => [...(aba.imagens ?? []), ...(aba.graficos ?? [])];
const MIN_GRAF_W = 120;
const MIN_GRAF_H = 80;
const CURSOR_ALCA: Record<ModoGrafico, string> = { mover: "move", n: "ns-resize", s: "ns-resize", e: "ew-resize", w: "ew-resize", ne: "nesw-resize", sw: "nesw-resize", nw: "nwse-resize", se: "nwse-resize" };
const alcas = (r: { x: number; y: number; w: number; h: number }): Array<[ModoGrafico, number, number]> => [
  ["nw", r.x, r.y], ["n", r.x + r.w / 2, r.y], ["ne", r.x + r.w, r.y],
  ["w", r.x, r.y + r.h / 2], ["e", r.x + r.w, r.y + r.h / 2],
  ["sw", r.x, r.y + r.h], ["s", r.x + r.w / 2, r.y + r.h], ["se", r.x + r.w, r.y + r.h],
];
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
  return `${est.italico ? "italic " : ""}${est.negrito ? "bold " : ""}${est.tamanho * PX}px ${pilhaDeFonte(est.fonte)}`;
}

export class VisualizadorPlanilha {
  readonly #raiz: HTMLElement;
  readonly #opcoes: OpcoesVisualizador;
  readonly #canvas: HTMLCanvasElement;
  readonly #rolagem: HTMLDivElement;
  readonly #espaco: HTMLDivElement;
  readonly #endereco: HTMLInputElement;
  readonly #conteudo: HTMLInputElement;
  #pincel: Estilo | null = null;
  #copia: { texto: string; dados: CopiaInterna } | null = null;
  readonly #barraAbas: HTMLDivElement;
  readonly #observador: ResizeObserver;
  #planilha: Planilha | null = null;
  #abaAtual = 0;
  /** Região "viva" com a descrição da célula ativa, para leitor de tela. */
  #anuncio!: HTMLElement;
  #ultimoAnuncio = "";
  #geo: Geometria = { x: [0], y: [0] };
  #sel: { l: number; c: number } | null = null;
  /** Ponta móvel da seleção (a outra é #sel, a célula ativa). */
  #foco: { l: number; c: number } | null = null;
  #selecionando = false;
  // --- toque (celular e tablet): toque seleciona, arrastar rola, dois toques editam, segurar e arrastar seleciona um intervalo, pinça muda o zoom
  #toques = new Map<number, { x: number; y: number }>();
  #toque: { id: number; x: number; y: number; rolou: boolean; evento: PointerEvent; timer: ReturnType<typeof setTimeout> | null } | null = null;
  #selecionandoPorToque = false;
  #ultimoToque: { t: number; l: number; c: number } | null = null;
  #duploToqueEm = 0;
  #pinca: { dist: number; zoom: number } | null = null;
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
  #graficoSel: Flutuante | null = null;
  #avaliador: Avaliador | null = null;
  #nomeAberto: string | null = null;
  #dica: HTMLElement | null = null;
  #balao: HTMLElement | null = null;
  #notaAberta: string | null = null;
  /** Arraste da alça de preenchimento: a seleção de origem e até onde vai. */
  #alca: { origem: Intervalo; destino: { sentido: Sentido; area: Intervalo } | null } | null = null;
  #menu: HTMLElement | null = null;
  #busca: HTMLElement | null = null;
  #fontesLocais: string[] = [];
  #fontesNegadas = false;
  readonly #imagens = new WeakMap<Uint8Array, ImageBitmap | null>();
  #arrasteGrafico: ArrasteGrafico | null = null;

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
    const campo = (): HTMLInputElement => {
      const c = document.createElement("input");
      c.type = "text";
      c.spellcheck = false;
      Object.assign(c.style, { border: `1px solid ${v("borda")}`, background: v("fundo"), color: v("barraTexto"), font: "inherit", padding: "3px 6px", borderRadius: "4px", outline: "none", minWidth: "0" });
      return c;
    };
    const icone = (t: string, titulo: string, cor: string): HTMLSpanElement => {
      const s = document.createElement("span");
      s.textContent = t;
      s.title = titulo;
      Object.assign(s.style, { color: cor, cursor: "pointer", padding: "0 3px", userSelect: "none", fontStyle: t === "fx" ? "italic" : "normal", fontWeight: t === "fx" ? "600" : "400" });
      return s;
    };
    this.#endereco = campo();
    this.#endereco.title = "Caixa de nome: digite uma célula (ex.: B7), um intervalo (A1:C5) ou um nome definido e tecle Enter; um nome novo dá nome à seleção";
    this.#endereco.style.width = "84px";
    this.#endereco.style.fontWeight = "600";
    this.#conteudo = campo();
    this.#conteudo.style.flex = "1";
    this.#conteudo.readOnly = !opcoes.editavel;
    const cancelar = icone("✕", "Cancelar (Esc)", "#c0392b");
    const confirmar = icone("✓", "Confirmar (Enter)", "#107c41");
    cancelar.addEventListener("click", () => this.#cancelarBarra());
    confirmar.addEventListener("click", () => this.#confirmarBarra());
    this.#conteudo.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        this.#confirmarBarra();
      } else if (e.key === "Escape") {
        e.preventDefault();
        this.#cancelarBarra();
      }
    });
    this.#endereco.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        this.#irParaEndereco(this.#endereco.value);
      } else if (e.key === "Escape") {
        e.preventDefault();
        this.#atualizarBarra();
        this.#rolagem.focus({ preventScroll: true });
      }
    });
    barra.append(this.#endereco, cancelar, confirmar, icone("fx", "Inserir função", v("barraTexto")), this.#conteudo);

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
    // a grade é desenhada em canvas, que o leitor de tela não enxerga: a região abaixo diz a célula ativa
    this.#canvas.setAttribute("aria-hidden", "true");
    this.#rolagem.setAttribute("role", "application");
    this.#rolagem.setAttribute("aria-roledescription", "planilha");
    this.#rolagem.setAttribute("aria-label", "Planilha. Use as setas para andar pelas células.");
    this.#anuncio = document.createElement("div");
    this.#anuncio.setAttribute("role", "status");
    this.#anuncio.setAttribute("aria-live", "polite");
    this.#anuncio.setAttribute("aria-atomic", "true");
    Object.assign(this.#anuncio.style, { position: "absolute", width: "1px", height: "1px", overflow: "hidden", clip: "rect(0 0 0 0)", whiteSpace: "nowrap" });
    this.#editor = document.createElement("input");
    this.#editor.dataset.editor = "1";
    Object.assign(this.#editor.style, { position: "absolute", display: "none", boxSizing: "border-box", border: `2px solid ${v("selecao")}`, padding: "0 3px", margin: "0", outline: "none", background: v("fundo"), color: v("barraTexto"), zIndex: "5" });
    this.#editor.addEventListener("keydown", (e) => this.#teclarEditor(e));
    this.#editor.addEventListener("blur", () => this.#confirmarEdicao());
    area.append(this.#canvas, this.#rolagem, this.#editor, this.#anuncio);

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
          imprimir: () => this.imprimir(),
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
    this.#rolagem.addEventListener("dblclick", (e) => {
      if (Date.now() - this.#duploToqueEm < 800) return; // o duplo toque já editou a célula
      this.#duploClique(e);
    });
    // deixa o navegador rolar com um dedo, mas a pinça é nossa (zoom da planilha, não da página)
    this.#rolagem.style.touchAction = "pan-x pan-y";
    this.#rolagem.addEventListener("pointercancel", (e) => this.#cancelarToque(e));
    // segurando e arrastando para selecionar, o dedo não pode rolar a página
    this.#rolagem.addEventListener("touchmove", (e) => {
      if (this.#selecionandoPorToque) e.preventDefault();
    }, { passive: false });
    this.#rolagem.addEventListener("keydown", (e) => this.#teclar(e));
    this.#rolagem.addEventListener("copy", (e) => this.#aoCopiar(e, false));
    this.#rolagem.addEventListener("cut", (e) => this.#aoCopiar(e, true));
    this.#rolagem.addEventListener("paste", (e) => this.#aoColar(e));
    this.#rolagem.addEventListener("contextmenu", (e) => this.#menuDeCelula(e));
    this.#observador = new ResizeObserver(() => this.#agendar());
    this.#observador.observe(area);
    this.#atualizarFaixa();
    // permissão dada numa visita anterior: já mostra as fontes do computador, sem perguntar
    if (opcoes.editavel && opcoes.faixa && podeLerFontesDoComputador()) {
      void permissaoDeFontesConcedida().then((sim) => {
        if (sim) void this.usarFontesDoComputador();
      });
    }
  }

  /** Abre a partir dos bytes de um .xlsx. Mostra a tela de carregamento enquanto lê. */
  /**
   * Abre um arquivo de planilha: .xlsx/.xlsm, .xls, .ods, .csv/.tsv/.txt, HTML com tabela ou XML 2003.
   * O conteúdo decide o formato; `nome` só desempata (ex.: .tsv) e vira o nome usado ao salvar.
   */
  async abrir(bytes: Uint8Array | ArrayBuffer, nome?: string): Promise<void> {
    const b = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    if (nome) this.#nomeAberto = nome;
    this.mostrarCarregando();
    try {
      // cede o quadro para a tela de carregamento aparecer antes da leitura (que trava a página)
      await new Promise<void>((ok) => setTimeout(ok, 30));
      this.definirPlanilha(await lerEmSegundoPlano(b, { ...this.#opcoes, ...(nome ? { nome } : {}) }));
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
    this.#carregarFontes(["Calibri", ...p.estilos.map((e) => e.fonte)]);
    this.#planilha = p;
    // Planilha gerada por script costuma trazer fórmulas sem o valor calculado: calcula só essas.
    recalcular(p, { regiao: this.#regiao, somenteSemValor: true });
    this.#historico.limpar();
    this.#editando = null;
    // abre na primeira aba visível (as ocultas continuam no arquivo)
    const primeira = Math.max(0, p.abas.findIndex((a) => !a.oculta));
    this.#abaAtual = primeira;
    this.#montarAbas();
    this.#trocarAba(primeira);
    this.#avisoCortada(p);
  }

  /** Faixa discreta no alto da grade quando o arquivo era maior que o limite de leitura. */
  #avisoCortada(p: Planilha): void {
    this.#raiz.querySelector("[data-aviso-cortada]")?.remove();
    const cortadas = p.abas.filter((a) => a.cortada).map((a) => a.nome);
    if (!cortadas.length) return;
    const aviso = document.createElement("div");
    aviso.dataset.avisoCortada = "1";
    aviso.setAttribute("role", "status");
    Object.assign(aviso.style, { position: "absolute", left: "50%", top: "8px", transform: "translateX(-50%)", zIndex: "800", display: "flex", gap: "10px", alignItems: "center", maxWidth: "90%", padding: "6px 10px", borderRadius: "8px", background: "#FFF4CE", color: "#3B2E00", border: "1px solid #E0C25A", font: "12px system-ui, sans-serif", boxShadow: "0 2px 8px rgba(0,0,0,.15)" });
    const texto = document.createElement("span");
    texto.textContent = `Arquivo muito grande: só uma parte foi carregada (${cortadas.join(", ")}). Salvar agora gravaria só essa parte.`;
    const fechar = document.createElement("button");
    fechar.type = "button";
    fechar.textContent = "✕";
    fechar.setAttribute("aria-label", "Fechar aviso");
    Object.assign(fechar.style, { border: "none", background: "transparent", cursor: "pointer", font: "inherit", color: "inherit" });
    fechar.addEventListener("click", () => aviso.remove());
    aviso.append(texto, fechar);
    if (getComputedStyle(this.#raiz).position === "static") this.#raiz.style.position = "relative";
    this.#raiz.append(aviso);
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
    const editar = !!this.#opcoes.editavel;
    (this.#planilha?.abas ?? []).forEach((a, i) => {
      if (a.oculta) return;
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = a.nome;
      b.dataset.aba = String(i);
      Object.assign(b.style, { border: "none", padding: "5px 14px", cursor: "pointer", background: "transparent", color: v("abaTexto"), font: "inherit", whiteSpace: "nowrap" });
      b.addEventListener("click", () => {
        this.#trocarAba(i);
        // como no Excel: depois de escolher a aba o foco volta para a grade (Ctrl+Z, setas…)
        this.#rolagem.focus({ preventScroll: true });
      });
      if (editar) {
        b.title = "Duplo clique para renomear; botão direito para mais opções";
        b.addEventListener("dblclick", () => void this.renomearAba(i));
        // arrastar a aba para outro lugar da barra
        b.draggable = true;
        b.addEventListener("dragstart", (e) => {
          e.dataTransfer?.setData("text/plain", `u2-aba:${i}`);
          if (e.dataTransfer) e.dataTransfer.effectAllowed = "move";
        });
        b.addEventListener("dragover", (e) => {
          if (e.dataTransfer?.types.includes("text/plain")) {
            e.preventDefault();
            b.style.outline = `2px solid ${v("selecao")}`;
          }
        });
        b.addEventListener("dragleave", () => (b.style.outline = ""));
        b.addEventListener("drop", (e) => {
          b.style.outline = "";
          const m = /^u2-aba:(\d+)$/.exec(e.dataTransfer?.getData("text/plain") ?? "");
          if (!m) return;
          e.preventDefault();
          this.moverAba(Number(m[1]), i);
        });
        b.addEventListener("contextmenu", (e) => {
          e.preventDefault();
          const p = this.#planilha;
          const visiveis = p ? abasVisiveis(p).length : 0;
          const ocultas = p ? p.abas.filter((x) => x.oculta === "hidden") : [];
          this.#abrirMenu(e.clientX, e.clientY, [
            ["Renomear", () => void this.renomearAba(i)],
            ["Duplicar", () => this.duplicarAba(i)],
            ["Mover para a esquerda", () => this.moverAba(i, i - 1), i > 0],
            ["Mover para a direita", () => this.moverAba(i, i + 1), !!p && i < p.abas.length - 1],
            ["Ocultar", () => this.ocultarAba(i, true), visiveis > 1],
            [ocultas.length ? `Reexibir… (${ocultas.length})` : "Reexibir…", () => this.#menuReexibir(e.clientX, e.clientY), ocultas.length > 0],
            ["Excluir", () => this.excluirAba(i), visiveis > 1],
          ]);
        });
      }
      this.#barraAbas.append(b);
    });
    if (editar && this.#planilha) {
      const mais = document.createElement("button");
      mais.type = "button";
      mais.textContent = "+";
      mais.title = "Nova aba";
      mais.setAttribute("aria-label", "Nova aba");
      Object.assign(mais.style, { border: "none", padding: "3px 12px", cursor: "pointer", background: "transparent", color: v("abaTexto"), font: "inherit", fontSize: "16px" });
      mais.addEventListener("click", () => this.novaAba());
      this.#barraAbas.append(mais);
    }
  }

  #pintarAbas(): void {
    for (const b of Array.from(this.#barraAbas.children) as HTMLElement[]) {
      const ativa = b.dataset.aba === String(this.#abaAtual);
      b.style.background = ativa ? v("abaAtivaBg") : "transparent";
      b.style.fontWeight = ativa ? "600" : "400";
      b.style.color = ativa ? v("selecao") : v("abaTexto");
      b.style.borderBottom = ativa ? `2px solid ${v("selecao")}` : "2px solid transparent";
    }
  }

  novaAba(): void {
    const p = this.#planilha;
    if (!p || !this.#opcoes.editavel) return;
    const aba = abaVazia(nomeLivre(p), this.#aba ?? undefined);
    this.#cancelarEdicao();
    this.#executar(comandoNovaAba(p, this.#abaAtual + 1, aba));
    this.#trocarAba(p.abas.indexOf(aba));
    this.#rolagem.focus({ preventScroll: true });
  }

  /** Duplica a aba `i` (logo depois dela) e vai para a cópia. Desfazível. */
  duplicarAba(i: number): void {
    const p = this.#planilha;
    const aba = p?.abas[i];
    if (!p || !aba || !this.#opcoes.editavel) return;
    this.#cancelarEdicao();
    const c = comandoDuplicarAba(p, aba);
    this.#executar(c);
    const copia = p.abas[i + 1];
    if (copia) this.#trocarAba(i + 1);
    this.#rolagem.focus({ preventScroll: true });
  }

  /** Renomeia a aba `i`; sem `nome`, pergunta. As fórmulas que a citam acompanham. */
  async renomearAba(i: number, nome?: string): Promise<boolean> {
    const p = this.#planilha;
    const aba = p?.abas[i];
    if (!p || !aba || !this.#opcoes.editavel) return false;
    let novo = nome ?? (await this.#perguntar("Novo nome da aba:", aba.nome));
    while (novo !== null) {
      const erro = erroDoNome(p, novo, aba);
      if (!erro) break;
      if (nome !== undefined) return false;
      novo = await this.#perguntar(`${erro} Outro nome:`, novo);
    }
    if (novo === null || novo.trim() === aba.nome || !p.abas.includes(aba)) return false;
    this.#executar(comandoRenomearAba(p, aba, novo));
    this.#rolagem.focus({ preventScroll: true });
    return true;
  }

  /** Oculta (ou reexibe) a aba `i`. A última aba visível não pode ser ocultada. */
  ocultarAba(i: number, ocultar: boolean): void {
    const p = this.#planilha;
    const aba = p?.abas[i];
    if (!p || !aba || !this.#opcoes.editavel) return;
    const c = comandoOcultarAba(p, aba, ocultar);
    if (!c) return;
    this.#cancelarEdicao();
    this.#executar(c);
    if (!ocultar) this.#trocarAba(i);
    this.#rolagem.focus({ preventScroll: true });
  }

  #menuReexibir(x: number, y: number): void {
    const p = this.#planilha;
    if (!p) return;
    const itens = p.abas.map((a, i) => [a, i] as const).filter(([a]) => a.oculta === "hidden").map(([a, i]) => [a.nome, () => this.ocultarAba(i, false)] as [string, () => void]);
    this.#abrirMenu(x, y, itens);
  }

  /** Muda a aba `de` para a posição `para` (0-based, contando as ocultas). Desfazível. */
  moverAba(de: number, para: number): void {
    const p = this.#planilha;
    const aba = p?.abas[de];
    if (!p || !aba || !this.#opcoes.editavel) return;
    const c = comandoMoverAba(p, aba, para);
    if (!c) return;
    this.#cancelarEdicao();
    this.#executar(c);
    this.#rolagem.focus({ preventScroll: true });
  }

  excluirAba(i: number): void {
    const p = this.#planilha;
    const aba = p?.abas[i];
    if (!p || !aba || aba.oculta || abasVisiveis(p).length < 2 || !this.#opcoes.editavel) return;
    this.#cancelarEdicao();
    this.#executar(comandoExcluirAba(p, aba));
    this.#rolagem.focus({ preventScroll: true });
  }

  /** Depois de um comando que mexeu nas abas: refaz a barra e continua na mesma aba (ou na vizinha). */
  #sincronizarAbas(mostrada: Aba | null): void {
    const abas = this.#planilha?.abas ?? [];
    this.#montarAbas();
    const i = mostrada && !mostrada.oculta ? abas.indexOf(mostrada) : -1;
    if (i < 0) {
      // a aba mostrada sumiu ou foi ocultada: vai para a visível mais próxima
      const perto = abas.map((a, k) => [a, k] as const).filter(([a]) => !a.oculta).sort((x, y) => Math.abs(x[1] - this.#abaAtual) - Math.abs(y[1] - this.#abaAtual))[0];
      this.#trocarAba(perto ? perto[1] : 0);
    }
    else {
      this.#abaAtual = i;
      this.#pintarAbas();
    }
  }

  #abrirMenu(x: number, y: number, itens: Array<[string, () => void, boolean?]>): void {
    this.#fecharMenu();
    const menu = document.createElement("div");
    menu.setAttribute("role", "menu");
    Object.assign(menu.style, { position: "fixed", zIndex: "1000", minWidth: "140px", padding: "4px", borderRadius: "8px", background: v("faixaBg"), border: `1px solid ${v("borda")}`, boxShadow: "0 6px 20px rgba(0,0,0,.25)", font: "13px system-ui, sans-serif" });
    for (const [texto, acao, ativo = true] of itens) {
      const b = document.createElement("button");
      b.type = "button";
      b.setAttribute("role", "menuitem");
      b.textContent = texto;
      b.disabled = !ativo;
      Object.assign(b.style, { display: "block", width: "100%", textAlign: "left", border: "none", background: "transparent", color: v("botaoTexto"), padding: "6px 10px", cursor: ativo ? "pointer" : "default", opacity: ativo ? "1" : "0.45", font: "inherit" });
      b.addEventListener("click", () => {
        this.#fecharMenu();
        acao();
      });
      menu.append(b);
    }
    this.#raiz.append(menu);
    this.#posicionarFlutuante(menu, x, y);
    this.#fecharAoClicarFora(menu);
  }

  #posicionarFlutuante(el: HTMLElement, x: number, y: number): void {
    el.style.left = `${Math.max(4, Math.min(x, window.innerWidth - el.offsetWidth - 4))}px`;
    el.style.top = `${Math.max(4, y + el.offsetHeight > window.innerHeight ? y - el.offsetHeight : y)}px`;
  }

  #fecharAoClicarFora(el: HTMLElement): void {
    this.#menu = el;
    const fora = (e: Event): void => {
      if (!el.isConnected) document.removeEventListener("pointerdown", fora, true);
      else if (!el.contains(e.target as Node)) {
        document.removeEventListener("pointerdown", fora, true);
        this.#fecharMenu();
      }
    };
    document.addEventListener("pointerdown", fora, true);
    el.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") this.#fecharMenu();
    });
  }

  #fecharMenu(): void {
    this.#menu?.remove();
    this.#menu = null;
  }

  // ---- localizar e substituir

  /** Abre a caixa de localizar (com `substituir`, também troca; só na edição). */
  abrirLocalizar(substituir = false): void {
    this.fecharLocalizar();
    const trocar = substituir && !!this.#opcoes.editavel;
    const caixa = document.createElement("div");
    caixa.setAttribute("role", "search");
    Object.assign(caixa.style, { position: "absolute", top: "6px", right: "22px", zIndex: "20", display: "flex", flexDirection: "column", gap: "8px", width: "330px", maxWidth: "calc(100% - 40px)", padding: "10px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, boxShadow: "0 6px 20px rgba(0,0,0,.25)", font: "13px system-ui, sans-serif" });
    const linha = (...els: HTMLElement[]): HTMLDivElement => {
      const d = document.createElement("div");
      Object.assign(d.style, { display: "flex", gap: "6px", alignItems: "center", flexWrap: "wrap" });
      d.append(...els);
      return d;
    };
    const campo = (rotulo: string): HTMLInputElement => {
      const i = document.createElement("input");
      i.placeholder = rotulo;
      i.setAttribute("aria-label", rotulo);
      Object.assign(i.style, { flex: "1", minWidth: "0", padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit" });
      return i;
    };
    const botao = (texto: string, acao: () => void, rotulo = texto): HTMLButtonElement => {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = texto;
      b.setAttribute("aria-label", rotulo);
      Object.assign(b.style, { padding: "4px 10px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", cursor: "pointer", font: "inherit" });
      b.addEventListener("click", acao);
      return b;
    };
    const marca = (texto: string): [HTMLLabelElement, HTMLInputElement] => {
      const r = document.createElement("label");
      const i = document.createElement("input");
      i.type = "checkbox";
      Object.assign(r.style, { display: "flex", gap: "4px", alignItems: "center" });
      r.append(i, texto);
      return [r, i];
    };
    const termo = campo("Localizar");
    const por = campo("Substituir por");
    const [rMaius, maius] = marca("Maiúsculas");
    const [rInteira, inteira] = marca("Célula inteira");
    const aviso = document.createElement("span");
    aviso.setAttribute("aria-live", "polite");
    const opcoes = (): OpcoesBusca => ({ maiusculas: maius.checked, celulaInteira: inteira.checked });
    const achar = (): Posicionada[] => (this.#aba ? localizar(this.#aba, termo.value, opcoes(), this.#regiao) : []);
    const ir = (passo: 1 | -1 | 0): void => {
      const lista = achar();
      if (!lista.length) {
        aviso.textContent = termo.value ? "Nada encontrado" : "";
        return;
      }
      const s0 = this.#sel ?? { l: 0, c: -1 };
      const depois = (p: Posicionada): number => p.l - s0.l || p.c - s0.c;
      let i = passo === -1 ? lista.map((p) => depois(p) < 0).lastIndexOf(true) : lista.findIndex((p) => (passo === 0 ? depois(p) >= 0 : depois(p) > 0));
      if (i < 0) i = passo === -1 ? lista.length - 1 : 0;
      const p = lista[i]!;
      this.#sel = { ...p };
      this.#foco = { ...p };
      this.#graficoSel = null;
      this.#aoMudarSelecao();
      aviso.textContent = `${i + 1} de ${lista.length}`;
    };
    const substituirEm = (todas: boolean): void => {
      const aba = this.#aba;
      const p = this.#planilha;
      if (!aba || !p) return;
      const lista = achar();
      const alvo = todas ? lista : lista.filter((x) => x.l === this.#sel?.l && x.c === this.#sel?.c);
      const mudancas = mudancasSubstituir(p, aba, alvo, termo.value, por.value, opcoes(), this.#regiao);
      this.#aplicar("Substituir", mudancas);
      if (todas) aviso.textContent = mudancas.length === 1 ? "1 célula alterada" : `${mudancas.length} células alteradas`;
      else ir(1);
    };
    termo.addEventListener("input", () => ir(0));
    for (const m of [maius, inteira]) m.addEventListener("change", () => ir(0));
    caixa.append(linha(termo, botao("↑", () => ir(-1), "Anterior"), botao("↓", () => ir(1), "Próximo"), botao("✕", () => this.fecharLocalizar(), "Fechar")));
    if (trocar) caixa.append(linha(por, botao("Substituir", () => substituirEm(false)), botao("Todos", () => substituirEm(true), "Substituir tudo")));
    caixa.append(linha(rMaius, rInteira, aviso));
    caixa.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") this.fecharLocalizar();
      else if (e.key === "Enter" && e.target === termo) {
        e.preventDefault();
        ir(e.shiftKey ? -1 : 1);
      }
    });
    this.#area.append(caixa);
    this.#busca = caixa;
    termo.focus();
  }

  fecharLocalizar(): void {
    if (!this.#busca) return;
    this.#busca.remove();
    this.#busca = null;
    this.#rolagem.focus({ preventScroll: true });
  }

  // ---- filtro

  /** Liga o filtro na seleção (ou no bloco de dados em volta da célula ativa); se já houver, desliga. */
  alternarFiltro(): void {
    const aba = this.#aba;
    if (!aba || !this.#opcoes.editavel) return;
    const antes = aba.filtro;
    const ocultas = new Set(aba.ocultaLinhas);
    let novo = antes;
    if (antes) novo = undefined;
    else {
      let r = this.#intervaloUtil();
      if (!r) return;
      if (r.l1 === r.l2 && r.c1 === r.c2) r = regiaoAtual(aba, { l: r.l1, c: r.c1 });
      if (r.l2 <= r.l1) return;
      novo = { intervalo: r, colunas: new Map() };
    }
    this.#executar({
      rotulo: "Filtro",
      fazer: () => {
        if (antes) mostrarTudo(aba, antes);
        aba.filtro = novo;
      },
      desfazer: () => {
        aba.filtro = antes;
        aba.ocultaLinhas = new Set(ocultas);
      },
    });
  }

  /** Mostra só as linhas cujo texto na coluna está em `marcados` (null = todas). */
  filtrarColuna(c: number, marcados: Iterable<string> | null): void {
    const aba = this.#aba;
    const f = aba?.filtro;
    if (!aba || !f) return;
    const colunas = new Map(f.colunas);
    if (marcados === null) colunas.delete(c);
    else colunas.set(c, new Set(marcados));
    const novo = { ...f, colunas };
    const ocultas = new Set(aba.ocultaLinhas);
    const fazer = (): void => {
      aba.filtro = novo;
      aplicarFiltro(aba, novo);
    };
    if (this.#opcoes.editavel) {
      this.#executar({
        rotulo: "Filtrar",
        fazer,
        desfazer: () => {
          aba.filtro = f;
          aba.ocultaLinhas = new Set(ocultas);
        },
      });
    } else {
      // só leitura: filtrar muda o que se vê, não o arquivo
      fazer();
      this.#montarGeometria(aba);
      this.#agendar();
    }
  }

  /** Retângulos (px sem zoom) dos botões ▼ no cabeçalho filtrado. */
  #botoesDoFiltro(aba: Aba): Array<{ c: number; x: number; y: number; lado: number }> {
    const f = aba.filtro;
    if (!f) return [];
    const { x, y } = this.#geo;
    const l = f.intervalo.l1;
    if (l + 1 >= y.length || aba.ocultaLinhas.has(l)) return [];
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const sx = this.#rolagem.scrollLeft / this.#zoom;
    const sy = this.#rolagem.scrollTop / this.#zoom;
    const saida: Array<{ c: number; x: number; y: number; lado: number }> = [];
    for (let c = f.intervalo.c1; c <= Math.min(f.intervalo.c2, x.length - 2); c++) {
      const largura = x[c + 1]! - x[c]!;
      const lado = Math.min(16, y[l + 1]! - y[l]! - 2, largura - 2);
      if (lado < 8) continue;
      const px = this.#lc + x[c + 1]! - (c < fc ? 0 : sx) - lado - 1;
      const py = this.#ac + y[l + 1]! - (l < fr ? 0 : sy) - lado - 1;
      if ((c >= fc && px < this.#lc + x[fc]!) || (l >= fr && py < this.#ac + y[fr]!)) continue;
      saida.push({ c, x: px, y: py, lado });
    }
    return saida;
  }

  #desenharFiltro(ctx: CanvasRenderingContext2D, aba: Aba): void {
    for (const b of this.#botoesDoFiltro(aba)) {
      const filtrada = aba.filtro!.colunas.has(b.c);
      ctx.fillStyle = this.#t.cab;
      ctx.fillRect(b.x, b.y, b.lado, b.lado);
      ctx.strokeStyle = this.#t.cabLinha;
      ctx.lineWidth = 1;
      ctx.strokeRect(b.x + 0.5, b.y + 0.5, b.lado - 1, b.lado - 1);
      ctx.fillStyle = filtrada ? this.#t.selecao : this.#t.cabTexto;
      const cx = b.x + b.lado / 2;
      const cy = b.y + b.lado / 2;
      ctx.beginPath();
      ctx.moveTo(cx - 4, cy - 2);
      ctx.lineTo(cx + 4, cy - 2);
      ctx.lineTo(cx, cy + 3);
      ctx.closePath();
      ctx.fill();
    }
  }

  #pontoDe(e: MouseEvent): { px: number; py: number } {
    const r = this.#rolagem.getBoundingClientRect();
    return { px: (e.clientX - r.left) / this.#zoom, py: (e.clientY - r.top) / this.#zoom };
  }

  #botaoSob(e: MouseEvent, aba: Aba): number | null {
    const { px, py } = this.#pontoDe(e);
    const b = this.#botoesDoFiltro(aba).find((x) => px >= x.x && px <= x.x + x.lado && py >= x.y && py <= x.y + x.lado);
    return b ? b.c : null;
  }

  #abrirFiltro(c: number, x: number, y: number): void {
    const aba = this.#aba;
    const f = aba?.filtro;
    if (!aba || !f) return;
    this.#fecharMenu();
    const caixa = document.createElement("div");
    caixa.setAttribute("role", "dialog");
    caixa.setAttribute("aria-label", "Filtro da coluna");
    Object.assign(caixa.style, { position: "fixed", zIndex: "1000", display: "flex", flexDirection: "column", gap: "6px", width: "230px", padding: "10px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, boxShadow: "0 6px 20px rgba(0,0,0,.25)", font: "13px system-ui, sans-serif" });
    const botao = (texto: string, acao: () => void): HTMLButtonElement => {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = texto;
      Object.assign(b.style, { padding: "5px 10px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", cursor: "pointer", font: "inherit", textAlign: "left" });
      b.addEventListener("click", () => {
        this.#fecharMenu();
        acao();
        this.#rolagem.focus({ preventScroll: true });
      });
      return b;
    };
    if (this.#opcoes.editavel) {
      const area = { ...f.intervalo, l1: f.intervalo.l1 + 1 };
      caixa.append(botao("Classificar de A a Z", () => this.#aplicar("Classificar", mudancasOrdenar(aba, area, c, true))), botao("Classificar de Z a A", () => this.#aplicar("Classificar", mudancasOrdenar(aba, area, c, false))));
    }
    const valores = valoresDaColuna(aba, f, c);
    const atuais = f.colunas.get(c);
    const lista = document.createElement("div");
    Object.assign(lista.style, { maxHeight: "200px", overflow: "auto", border: `1px solid ${v("borda")}`, borderRadius: "6px", padding: "4px 6px" });
    const item = (rotulo: string, marcado: boolean): HTMLInputElement => {
      const r = document.createElement("label");
      const i = document.createElement("input");
      i.type = "checkbox";
      i.checked = marcado;
      Object.assign(r.style, { display: "flex", gap: "6px", alignItems: "center", padding: "2px 0", whiteSpace: "nowrap" });
      r.append(i, rotulo);
      lista.append(r);
      return i;
    };
    const todos = item("(Selecionar tudo)", !atuais);
    const caixas = valores.map((t) => [t, item(t === "" ? "(Vazias)" : t, !atuais || atuais.has(t))] as const);
    todos.addEventListener("change", () => caixas.forEach(([, i]) => (i.checked = todos.checked)));
    lista.addEventListener("change", () => (todos.checked = caixas.every(([, i]) => i.checked)));
    const aplicar = botao("Aplicar", () => {
      const marcados = caixas.filter(([, i]) => i.checked).map(([t]) => t);
      this.filtrarColuna(c, marcados.length === valores.length ? null : marcados);
    });
    caixa.append(lista, aplicar, botao("Limpar filtro desta coluna", () => this.filtrarColuna(c, null)));
    this.#raiz.append(caixa);
    this.#posicionarFlutuante(caixa, x, y);
    this.#fecharAoClicarFora(caixa);
    aplicar.focus();
  }

  // ---- notas (comentários) e links

  #linkEm(l: number, c: number): Link | null {
    return this.#aba?.links?.get(chave(l, c)) ?? null;
  }

  /** Mostra a nota (ou o endereço do link) da célula sob o mouse. Devolve true se há link ali. */
  #mostrarNotaSob(e: PointerEvent): boolean {
    const aba = this.#aba;
    const alvo = aba && (aba.comentarios?.size || aba.links?.size) ? this.#alvo(e) : null;
    const k = alvo?.zona === "celula" ? chave(alvo.l, alvo.c) : null;
    if (k === this.#notaAberta) return !!(k && aba?.links?.has(k));
    this.#notaAberta = k;
    this.#balao?.remove();
    this.#balao = null;
    if (!aba || !alvo || !k) return false;
    const nota = aba.comentarios?.get(k);
    const link = aba.links?.get(k);
    if (!nota && !link) return false;
    const b = document.createElement("div");
    b.setAttribute("role", "tooltip");
    Object.assign(b.style, { position: "fixed", zIndex: "950", maxWidth: "280px", padding: "6px 9px", borderRadius: "4px", background: nota ? "#FFFFE1" : v("faixaBg"), color: nota ? "#222" : v("botaoTexto"), border: `1px solid ${nota ? "#A0A0A0" : v("borda")}`, boxShadow: "0 3px 10px rgba(0,0,0,.2)", font: "12px system-ui, sans-serif", pointerEvents: "none", whiteSpace: "pre-wrap", overflowWrap: "anywhere" });
    if (nota) {
      if (nota.autor) {
        const a = document.createElement("strong");
        a.textContent = `${nota.autor}:`;
        a.style.display = "block";
        b.append(a);
      }
      b.append(nota.texto);
    }
    if (link) {
      const t = document.createElement("div");
      if (nota) t.style.marginTop = "6px";
      t.textContent = `${link.dica ?? link.url ?? link.local ?? ""}\n${this.#opcoes.editavel ? "Ctrl + clique para abrir" : "Clique para abrir"}`;
      b.append(t);
    }
    this.#raiz.append(b);
    this.#balao = b;
    this.#posicionarFlutuante(b, e.clientX + 14, e.clientY + 16);
    return !!link;
  }

  /** Abre um link: endereço externo numa aba nova (só http, https, mailto e tel) ou a célula de destino. */
  abrirLink(link: Link): void {
    if (link.url) {
      const url = urlSegura(link.url);
      if (!url) {
        void this.#escolher("Link bloqueado", `Este link não foi aberto porque não é um endereço da internet ou de e-mail:\n${link.url}`, ["OK"]);
        return;
      }
      if (this.#opcoes.aoAbrirLink) this.#opcoes.aoAbrirLink(url);
      else window.open(url, "_blank", "noopener,noreferrer");
      return;
    }
    if (!link.local) return;
    const p = this.#planilha;
    const { aba, ref } = destinoLocal(link.local);
    const i = aba === null ? this.#abaAtual : (p?.abas.findIndex((a) => a.nome.toLowerCase() === aba.toLowerCase()) ?? -1);
    if (i < 0) return;
    if (i !== this.#abaAtual) this.#trocarAba(i);
    this.#irParaEndereco(ref);
  }

  /** Cria, troca ou apaga (texto vazio) a nota da célula ativa. */
  async editarComentario(): Promise<void> {
    const aba = this.#aba;
    const a = this.#sel;
    if (!aba || !a || !this.#opcoes.editavel) return;
    const k = chave(a.l, a.c);
    const atual = aba.comentarios?.get(k);
    const texto = await this.#perguntar(atual ? "Nota da célula (apague o texto para excluir):" : "Nota da célula:", atual?.texto ?? "", true);
    if (texto === null || texto === (atual?.texto ?? "")) return;
    const novo: Comentario | null = texto.trim() ? { autor: atual?.autor ?? this.#opcoes.autor ?? "", texto } : null;
    this.#trocarPorCelula("comentarios", k, novo, novo ? (atual ? "Editar nota" : "Nova nota") : "Excluir nota");
  }

  /** Cria, troca ou apaga (texto vazio) o link da célula ativa. Aceita endereço da internet, e-mail ou Aba!A1. */
  async editarLink(): Promise<void> {
    const aba = this.#aba;
    const p = this.#planilha;
    const a = this.#sel;
    if (!aba || !p || !a || !this.#opcoes.editavel) return;
    const k = chave(a.l, a.c);
    const atual = aba.links?.get(k);
    let texto = await this.#perguntar("Endereço do link (site, e-mail ou Aba!A1):", atual?.url ?? atual?.local ?? "");
    while (texto !== null && texto.trim()) {
      const t = texto.trim();
      const local = /^(?:'[^']+'|[^!]+)!\$?[A-Za-z]{1,3}\$?\d+$/.test(t) && !/^[a-z]+:\/\//i.test(t);
      const url = local ? null : urlSegura(t);
      if (local || url) {
        const link: Link = local ? { local: t } : { url: url! };
        // como o Excel: a célula vazia recebe o endereço, e o texto fica azul e sublinhado (se não tiver cor própria)
        const cel = aba.celulas.get(k);
        let depois = cel?.texto ? cel : mudancaTexto(p, aba, a.l, a.c, t, this.#regiao).depois;
        const est = p.estilos[depois?.estilo ?? 0];
        if (depois && est?.corAutomatica) depois = { ...depois, estilo: estiloDerivado(p, depois.estilo, { cor: "#0563C1", sublinhado: true }) };
        const mudancas: Mudanca[] = depois !== cel ? [{ aba, chave: k, antes: cel, depois }] : [];
        this.#trocarPorCelula("links", k, link, atual ? "Editar link" : "Inserir link", mudancas.length ? comandoCelulas("", mudancas) : null);
        return;
      }
      texto = await this.#perguntar("Esse endereço não pode ser usado. Escreva um site (https://…), um e-mail ou Aba!A1:", t);
    }
    if (texto !== null && atual) this.#trocarPorCelula("links", k, null, "Remover link");
  }

  #trocarPorCelula<K extends "comentarios" | "links">(campo: K, k: string, valor: (K extends "comentarios" ? Comentario : Link) | null, rotulo: string, celulas?: Comando | null): void {
    const aba = this.#aba;
    if (!aba) return;
    const antes = aba[campo] as Map<string, unknown> | undefined;
    const depois = new Map(antes ?? []);
    if (valor) depois.set(k, valor);
    else depois.delete(k);
    const fixar = (m: Map<string, unknown> | undefined): void => {
      (aba as unknown as Record<string, unknown>)[campo] = m && m.size ? m : undefined;
      this.#notaAberta = null;
      this.#balao?.remove();
      this.#balao = null;
      this.#agendar();
    };
    this.#executar({
      rotulo,
      fazer: () => {
        celulas?.fazer();
        fixar(depois);
      },
      desfazer: () => {
        celulas?.desfazer();
        fixar(antes);
      },
    });
  }

  // ---- tabelas ("Formatar como tabela")

  #estadoTabela(): EstadoTabela | null {
    const a = this.#sel;
    const t = a ? tabelaEm(this.#aba ?? undefined, a.l, a.c) : null;
    return t ? { nome: t.nome, totais: t.totais, zebradas: t.linhasZebradas, primeira: t.primeiraColuna, ultima: t.ultimaColuna } : null;
  }

  /** Cria a tabela na seleção (ou na região de dados em volta da célula), troca o estilo ou liga/desliga opções. */
  tabela(acao: AcaoTabela): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const a = this.#sel;
    if (!aba || !p || !a || !this.#opcoes.editavel) return;
    const atual = tabelaEm(aba, a.l, a.c);
    if (!atual) {
      if (acao === "remover" || acao === "totais" || acao === "zebradas" || acao === "primeira" || acao === "ultima") return;
      let r = this.#intervaloUtil();
      if (!r) return;
      if (r.l1 === r.l2 && r.c1 === r.c2) r = regiaoAtual(aba, { l: r.l1, c: r.c1 });
      if (aba.tabelas?.some((t) => !(t.intervalo.l2 < r!.l1 || t.intervalo.l1 > r!.l2 || t.intervalo.c2 < r!.c1 || t.intervalo.c1 > r!.c2))) {
        void this.#escolher("Formatar como tabela", "A seleção encosta em outra tabela. Escolha células fora dela.", ["OK"]);
        return;
      }
      if (aba.mesclagens.some((m) => !(m.l2 < r!.l1 || m.l1 > r!.l2 || m.c2 < r!.c1 || m.c1 > r!.c2))) {
        void this.#escolher("Formatar como tabela", "Tabelas não podem ter células mescladas. Desfaça a mesclagem e tente de novo.", ["OK"]);
        return;
      }
      if (r.l2 === r.l1) r = { ...r, l2: r.l1 + 1 }; // só o cabeçalho: ganha uma linha de dados
      const nova: Tabela = { nome: nomeDeTabelaLivre(p), intervalo: r, estilo: typeof acao === "object" ? acao.estilo : "TableStyleMedium2", cabecalho: true, totais: false, linhasZebradas: true, colunasZebradas: false, primeiraColuna: false, ultimaColuna: false };
      // cabeçalho vazio ganha "Coluna1", "Coluna2"... como no Excel
      const mudancas: Mudanca[] = [];
      for (let c = r.c1; c <= r.c2; c++) if (!aba.celulas.get(chave(r.l1, c))?.texto) mudancas.push(mudancaTexto(p, aba, r.l1, c, `Coluna${c - r.c1 + 1}`, this.#regiao));
      const filtroAntes = aba.filtro;
      const ocultas = new Set(aba.ocultaLinhas);
      const tabelasAntes = aba.tabelas;
      const celulas = mudancas.length ? comandoCelulas("", mudancas) : null;
      this.#executar({
        rotulo: "Formatar como tabela",
        fazer: () => {
          celulas?.fazer();
          aba.tabelas = [...(tabelasAntes ?? []), nova];
          if (!aba.filtro) aba.filtro = { intervalo: { ...r! }, colunas: new Map(), tabela: nova.nome };
          this.#montarGeometria(aba);
        },
        desfazer: () => {
          celulas?.desfazer();
          aba.tabelas = tabelasAntes;
          aba.filtro = filtroAntes;
          aba.ocultaLinhas = new Set(ocultas);
          this.#montarGeometria(aba);
        },
      });
      return;
    }
    if (acao === "remover") {
      // converter em intervalo: as células ficam, mas com as cores gravadas nelas (como o Excel faz)
      const tabelasAntes = aba.tabelas;
      const filtroAntes = aba.filtro;
      const ocultas = new Set(aba.ocultaLinhas);
      const mudancas = this.#mudancasParaFixarEstilo(atual);
      const celulas = mudancas.length ? comandoCelulas("", mudancas) : null;
      this.#executar({
        rotulo: "Converter em intervalo",
        fazer: () => {
          celulas?.fazer();
          aba.tabelas = (tabelasAntes ?? []).filter((t) => t !== atual);
          if (!aba.tabelas.length) aba.tabelas = undefined;
          if (aba.filtro?.tabela === atual.nome) {
            mostrarTudo(aba, aba.filtro);
            aba.filtro = undefined;
          }
          this.#montarGeometria(aba);
        },
        desfazer: () => {
          celulas?.desfazer();
          aba.tabelas = tabelasAntes;
          aba.filtro = filtroAntes;
          aba.ocultaLinhas = new Set(ocultas);
          this.#montarGeometria(aba);
        },
      });
      return;
    }
    if (acao === "totais") {
      this.#alternarTotais(atual);
      return;
    }
    const nova: Tabela = { ...atual };
    if (typeof acao === "object") nova.estilo = acao.estilo;
    else if (acao === "zebradas") nova.linhasZebradas = !atual.linhasZebradas;
    else if (acao === "primeira") nova.primeiraColuna = !atual.primeiraColuna;
    else if (acao === "ultima") nova.ultimaColuna = !atual.ultimaColuna;
    else return;
    this.#trocarTabela(atual, nova, typeof acao === "object" ? "Estilo da tabela" : "Opções da tabela");
  }

  #trocarTabela(antes: Tabela, depois: Tabela, rotulo: string, celulas?: Comando | null): void {
    const aba = this.#aba;
    if (!aba) return;
    const lista = aba.tabelas ?? [];
    this.#executar({
      rotulo,
      fazer: () => {
        celulas?.fazer();
        aba.tabelas = lista.map((t) => (t === antes ? depois : t));
        this.#montarGeometria(aba);
      },
      desfazer: () => {
        celulas?.desfazer();
        aba.tabelas = lista;
        this.#montarGeometria(aba);
      },
    });
  }

  /** Liga a linha de totais (uma linha a mais, com "Total" e a soma da última coluna) ou desliga (apaga essa linha). */
  #alternarTotais(t: Tabela): void {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!aba || !p) return;
    const i = t.intervalo;
    if (t.totais) {
      const mudancas: Mudanca[] = [];
      for (let c = i.c1; c <= i.c2; c++) if (aba.celulas.has(chave(i.l2, c))) mudancas.push(mudancaRemover(aba, i.l2, c));
      this.#trocarTabela(t, { ...t, totais: false, intervalo: { ...i, l2: i.l2 - 1 }, totaisColunas: undefined }, "Tirar linha de totais", mudancas.length ? comandoCelulas("", mudancas) : null);
      return;
    }
    const l = i.l2 + 1;
    for (let c = i.c1; c <= i.c2; c++) {
      if (aba.celulas.get(chave(l, c))?.texto) {
        void this.#escolher("Linha de totais", "A linha logo abaixo da tabela tem dados. Libere essa linha e tente de novo.", ["OK"]);
        return;
      }
    }
    const ini = t.cabecalho ? i.l1 + 1 : i.l1;
    const col = indiceParaColuna(i.c2);
    const mudancas = [mudancaTexto(p, aba, l, i.c1, "Total", this.#regiao)];
    if (i.c2 > i.c1) mudancas.push(mudancaTexto(p, aba, l, i.c2, `=SUBTOTAL(109;${col}${ini + 1}:${col}${i.l2 + 1})`, this.#regiao));
    const totaisColunas = Array.from({ length: i.c2 - i.c1 + 1 }, (_, k) => (k === 0 ? { rotulo: "Total" } : {}));
    this.#trocarTabela(t, { ...t, totais: true, intervalo: { ...i, l2: l }, totaisColunas }, "Linha de totais", comandoCelulas("", mudancas));
  }

  /** Grava nas células as cores que vinham da tabela, para não sumirem ao converter em intervalo. */
  #mudancasParaFixarEstilo(t: Tabela): Mudanca[] {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!aba || !p) return [];
    const mudancas: Mudanca[] = [];
    const i = t.intervalo;
    for (let l = i.l1; l <= i.l2; l++) {
      for (let c = i.c1; c <= i.c2; c++) {
        const e = efeitoDaTabela(t, l, c, p.tema);
        if (!e) continue;
        const cel = aba.celulas.get(chave(l, c));
        const est = p.estilos[cel?.estilo ?? 0]!;
        const ajuste: AjusteEstilo = {};
        if (e.fundo && !est.fundo) ajuste.fundo = e.fundo;
        if (e.cor && est.corAutomatica) ajuste.cor = e.cor;
        if (e.negrito && !est.negrito) ajuste.negrito = true;
        if (e.bordas) {
          const b = { ...est.bordas };
          for (const lado of ["esq", "dir", "cima", "baixo"] as const) if (!b[lado] && e.bordas[lado]) b[lado] = e.bordas[lado];
          ajuste.bordas = b;
        }
        if (Object.keys(ajuste).length) mudancas.push(mudancaEstilo(p, aba, l, c, ajuste));
      }
    }
    return mudancas;
  }

  // ---- validação de dados

  /** Regra de lista da célula ativa (com seta visível), ou null. */
  #regraDaLista(): Validacao | null {
    const a = this.#sel;
    const v = a ? validacaoDaCelula(this.#aba ?? undefined, a.l, a.c) : null;
    return v && v.tipo === "list" && v.mostrarSeta && this.#opcoes.editavel ? v : null;
  }

  /** Botão ▼ ao lado da célula ativa (px sem zoom), como no Excel. */
  #setaLista(): { x: number; y: number; lado: number } | null {
    const aba = this.#aba;
    const a = this.#sel;
    if (!aba || !a || this.#editando || !this.#regraDaLista()) return null;
    const m = expandirMesclagens(aba, { l1: a.l, c1: a.c, l2: a.l, c2: a.c });
    const { x, y } = this.#geo;
    if (m.c2 + 1 >= x.length || m.l2 + 1 >= y.length) return null;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const lado = Math.max(12, Math.min(18, y[m.l2 + 1]! - y[m.l1]!));
    const px = this.#lc + x[m.c2 + 1]! - (m.c2 < fc ? 0 : this.#rolagem.scrollLeft / this.#zoom) + 2;
    const py = this.#ac + y[m.l2 + 1]! - (m.l2 < fr ? 0 : this.#rolagem.scrollTop / this.#zoom) - lado;
    return { x: px, y: py, lado };
  }

  #desenharSetaLista(ctx: CanvasRenderingContext2D): void {
    const b = this.#setaLista();
    if (!b) return;
    ctx.fillStyle = this.#t.cab;
    ctx.fillRect(b.x, b.y, b.lado, b.lado);
    ctx.strokeStyle = this.#t.cabLinha;
    ctx.lineWidth = 1;
    ctx.strokeRect(b.x + 0.5, b.y + 0.5, b.lado - 1, b.lado - 1);
    ctx.fillStyle = this.#t.cabTexto;
    const cx = b.x + b.lado / 2;
    const cy = b.y + b.lado / 2;
    ctx.beginPath();
    ctx.moveTo(cx - 4, cy - 2);
    ctx.lineTo(cx + 4, cy - 2);
    ctx.lineTo(cx, cy + 3);
    ctx.closePath();
    ctx.fill();
  }

  #sobSetaLista(e: MouseEvent): boolean {
    const b = this.#setaLista();
    if (!b) return false;
    const { px, py } = this.#pontoDe(e);
    return px >= b.x && px <= b.x + b.lado && py >= b.y && py <= b.y + b.lado;
  }

  /** Abre a lista suspensa da célula ativa (clique na ▼ ou Alt+↓). */
  abrirLista(): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const a = this.#sel;
    const regra = this.#regraDaLista();
    if (!aba || !p || !a || !regra) return;
    const opcoes = opcoesDaLista(p, this.#abaAtual, regra, a.l, a.c, this.#regiao);
    this.#fecharMenu();
    const caixa = document.createElement("div");
    caixa.setAttribute("role", "listbox");
    caixa.setAttribute("aria-label", "Opções da célula");
    Object.assign(caixa.style, { position: "fixed", zIndex: "1000", minWidth: "140px", maxHeight: "220px", overflow: "auto", padding: "4px", borderRadius: "8px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, boxShadow: "0 6px 20px rgba(0,0,0,.25)", font: "13px system-ui, sans-serif" });
    const atual = aba.celulas.get(chave(a.l, a.c))?.texto ?? "";
    const itens = opcoes.map((t) => {
      const o = document.createElement("div");
      o.setAttribute("role", "option");
      o.tabIndex = -1;
      o.textContent = t;
      o.setAttribute("aria-selected", String(t === atual));
      Object.assign(o.style, { padding: "4px 8px", borderRadius: "4px", cursor: "pointer", whiteSpace: "nowrap" });
      o.addEventListener("click", () => escolher(t));
      o.addEventListener("pointerenter", () => o.focus());
      o.addEventListener("focus", () => (o.style.background = v("hover")));
      o.addEventListener("blur", () => (o.style.background = "transparent"));
      caixa.append(o);
      return o;
    });
    if (!itens.length) {
      const vazio = document.createElement("div");
      vazio.textContent = "(lista vazia)";
      Object.assign(vazio.style, { padding: "4px 8px", opacity: ".7" });
      caixa.append(vazio);
    }
    const escolher = (t: string): void => {
      this.#fecharMenu();
      this.#rolagem.focus({ preventScroll: true });
      this.#aplicar("Escolher da lista", [mudancaTexto(p, aba, a.l, a.c, t, this.#regiao)]);
    };
    caixa.addEventListener("keydown", (e) => {
      const i = itens.indexOf(document.activeElement as HTMLDivElement);
      if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        itens[Math.max(0, Math.min(itens.length - 1, i + (e.key === "ArrowDown" ? 1 : -1)))]?.focus();
      } else if (e.key === "Enter" && i >= 0) {
        e.preventDefault();
        escolher(opcoes[i]!);
      } else if (e.key === "Escape") this.#rolagem.focus({ preventScroll: true });
    });
    this.#raiz.append(caixa);
    const r = this.#rolagem.getBoundingClientRect();
    const b = this.#setaLista();
    const m = expandirMesclagens(aba, { l1: a.l, c1: a.c, l2: a.l, c2: a.c });
    const { x } = this.#geo;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const esquerda = this.#lc + x[m.c1]! - (m.c1 < fc ? 0 : this.#rolagem.scrollLeft / this.#zoom);
    this.#posicionarFlutuante(caixa, r.left + esquerda * this.#zoom, r.top + ((b?.y ?? 0) + (b?.lado ?? 0)) * this.#zoom + 2);
    this.#fecharAoClicarFora(caixa);
    (itens.find((o) => o.getAttribute("aria-selected") === "true") ?? itens[0])?.focus();
  }

  /** A regra de validação que recusa a mudança, ou null se pode gravar. */
  #regraQueBarra(l: number, c: number, m: Mudanca): Validacao | null {
    const p = this.#planilha;
    const regra = validacaoDaCelula(this.#aba ?? undefined, l, c);
    if (!p || !regra || !regra.mostrarErro || m.depois?.formula !== undefined) return null;
    return valorValido(p, this.#abaAtual, regra, l, c, m.depois?.valor ?? null, this.#regiao) ? null : regra;
  }

  /** Valor fora da regra: "Parar" recusa (tentar de novo / cancelar); "Aviso" e "Informação" deixam gravar. */
  async #avisarInvalido(regra: Validacao, l: number, c: number, m: Mudanca, texto: string): Promise<void> {
    const msg = mensagemDeErro(regra);
    const titulo = regra.tituloErro || "Valor não permitido";
    const estilo = regra.estiloErro ?? "stop";
    const botoes = estilo === "stop" ? ["Tentar de novo", "Cancelar"] : estilo === "warning" ? ["Gravar assim mesmo", "Corrigir", "Cancelar"] : ["OK", "Cancelar"];
    const r = await this.#escolher(titulo, estilo === "warning" ? `${msg} Deseja continuar?` : msg, botoes);
    if (r === "Gravar assim mesmo" || r === "OK") {
      this.#aplicar("Editar célula", [m]);
      return;
    }
    if (r === "Tentar de novo" || r === "Corrigir") {
      this.#sel = { l, c };
      this.#foco = { l, c };
      this.#aoMudarSelecao();
      this.editarCelula(texto);
    }
  }

  /** Caixa com botões (sem o `confirm` do navegador). Devolve o texto do botão, ou null (Esc). */
  #escolher(titulo: string, mensagem: string, botoes: string[]): Promise<string | null> {
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("div");
      caixa.setAttribute("role", "alertdialog");
      caixa.setAttribute("aria-label", titulo);
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "12px", width: "340px", maxWidth: "90%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const t = document.createElement("strong");
      t.textContent = titulo;
      const corpo = document.createElement("div");
      corpo.textContent = mensagem;
      corpo.style.whiteSpace = "pre-wrap";
      const linha = document.createElement("div");
      Object.assign(linha.style, { display: "flex", justifyContent: "flex-end", gap: "8px", flexWrap: "wrap" });
      const fechar = (x: string | null): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      };
      const els = botoes.map((rotulo) => {
        const b = document.createElement("button");
        b.type = "button";
        b.textContent = rotulo;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        b.addEventListener("click", () => fechar(rotulo));
        return b;
      });
      linha.append(...els);
      caixa.append(t, corpo, linha);
      fundo.append(caixa);
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(null);
      });
      this.#raiz.append(fundo);
      els[0]?.focus();
    });
  }

  /** Abre o editor da célula ativa já com um texto (usado ao "tentar de novo"). */
  editarCelula(texto: string): void {
    const a = this.#sel;
    if (!a || !this.#opcoes.editavel) return;
    this.#iniciarEdicao(texto);
  }

  #mostrarMensagemDeEntrada(): void {
    this.#dica?.remove();
    this.#dica = null;
    const aba = this.#aba;
    const a = this.#sel;
    const regra = a ? validacaoDaCelula(aba ?? undefined, a.l, a.c) : null;
    if (!aba || !a || !regra?.mostrarEntrada || !(regra.tituloEntrada || regra.mensagemEntrada)) return;
    const dica = document.createElement("div");
    dica.setAttribute("role", "tooltip");
    Object.assign(dica.style, { position: "fixed", zIndex: "900", maxWidth: "260px", padding: "6px 9px", borderRadius: "6px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, boxShadow: "0 3px 10px rgba(0,0,0,.2)", font: "12px system-ui, sans-serif", pointerEvents: "none", whiteSpace: "pre-wrap" });
    if (regra.tituloEntrada) {
      const t = document.createElement("strong");
      t.textContent = regra.tituloEntrada;
      t.style.display = "block";
      dica.append(t);
    }
    if (regra.mensagemEntrada) dica.append(regra.mensagemEntrada);
    const { x, y } = this.#geo;
    const m = expandirMesclagens(aba, { l1: a.l, c1: a.c, l2: a.l, c2: a.c });
    if (m.c2 + 1 >= x.length || m.l2 + 1 >= y.length) return;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const r = this.#rolagem.getBoundingClientRect();
    const px = this.#lc + x[m.c1]! - (m.c1 < fc ? 0 : this.#rolagem.scrollLeft / this.#zoom);
    const py = this.#ac + y[m.l2 + 1]! - (m.l2 < fr ? 0 : this.#rolagem.scrollTop / this.#zoom);
    this.#raiz.append(dica);
    this.#dica = dica;
    dica.style.left = `${r.left + px * this.#zoom + 12}px`;
    dica.style.top = `${r.top + py * this.#zoom + 6}px`;
  }

  /** Cria ou troca a validação das células selecionadas (caixa própria, sem `prompt`). */
  async editarValidacao(): Promise<void> {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!aba || !r || !this.#opcoes.editavel) return;
    const atual = validacaoDaCelula(aba, r.l1, r.c1);
    const nova = await this.#dialogoValidacao(r, atual);
    if (nova === undefined) return;
    this.#trocarValidacoes("Validação de dados", nova ? [...this.#semValidacaoEm(aba, r), nova] : this.#semValidacaoEm(aba, r));
  }

  /** Tira a validação das células selecionadas. */
  limparValidacao(): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!aba || !r || !aba.validacoes?.length) return;
    this.#trocarValidacoes("Remover validação", this.#semValidacaoEm(aba, r));
  }

  /** Validações da aba sem a parte que cai no intervalo (um intervalo cortado vira pedaços). */
  #semValidacaoEm(aba: Aba, r: Intervalo): Validacao[] {
    const cortar = (i: Intervalo): Intervalo[] => {
      if (i.l2 < r.l1 || i.l1 > r.l2 || i.c2 < r.c1 || i.c1 > r.c2) return [i];
      const pedacos: Intervalo[] = [];
      if (i.l1 < r.l1) pedacos.push({ ...i, l2: r.l1 - 1 });
      if (i.l2 > r.l2) pedacos.push({ ...i, l1: r.l2 + 1 });
      const l1 = Math.max(i.l1, r.l1);
      const l2 = Math.min(i.l2, r.l2);
      if (i.c1 < r.c1) pedacos.push({ l1, l2, c1: i.c1, c2: r.c1 - 1 });
      if (i.c2 > r.c2) pedacos.push({ l1, l2, c1: r.c2 + 1, c2: i.c2 });
      return pedacos;
    };
    return (aba.validacoes ?? []).flatMap((x) => {
      const intervalos = x.intervalos.flatMap(cortar);
      return intervalos.length ? [{ ...x, intervalos }] : [];
    });
  }

  #trocarValidacoes(rotulo: string, novas: Validacao[]): void {
    const aba = this.#aba;
    if (!aba) return;
    const antes = aba.validacoes;
    const depois = novas.length ? novas : undefined;
    this.#executar({
      rotulo,
      fazer: () => {
        aba.validacoes = depois;
        this.#mostrarMensagemDeEntrada();
        this.#agendar();
      },
      desfazer: () => {
        aba.validacoes = antes;
        this.#mostrarMensagemDeEntrada();
        this.#agendar();
      },
    });
  }

  /** Formulário da validação. undefined = cancelou; null = "Qualquer valor" (remove). */
  #dialogoValidacao(r: Intervalo, atual: Validacao | null): Promise<Validacao | null | undefined> {
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Validação de dados");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "360px", maxWidth: "92%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const estiloCampo = { padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit" };
      const campo = <T extends HTMLElement>(rotulo: string, el: T): { linha: HTMLLabelElement; el: T } => {
        const l = document.createElement("label");
        Object.assign(l.style, { display: "flex", flexDirection: "column", gap: "4px" });
        Object.assign(el.style, estiloCampo);
        l.append(rotulo, el);
        return { linha: l, el };
      };
      const select = (opcoes: Array<[string, string]>, valor: string): HTMLSelectElement => {
        const s = document.createElement("select");
        for (const [v1, t] of opcoes) s.append(new Option(t, v1));
        s.value = valor;
        for (const o of Array.from(s.options)) Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
        return s;
      };
      const input = (valor = ""): HTMLInputElement => {
        const i = document.createElement("input");
        i.value = valor;
        return i;
      };
      const titulo = document.createElement("strong");
      titulo.textContent = "Validação de dados";
      const tipo = campo("Permitir", select([["any", "Qualquer valor"], ["list", "Lista"], ["whole", "Número inteiro"], ["decimal", "Decimal"], ["date", "Data"], ["time", "Hora"], ["textLength", "Tamanho do texto"], ["custom", "Personalizado (fórmula)"]], atual?.tipo ?? "list"));
      const op = campo("Dados", select([["between", "Entre"], ["notBetween", "Não está entre"], ["equal", "Igual a"], ["notEqual", "Diferente de"], ["greaterThan", "Maior que"], ["lessThan", "Menor que"], ["greaterThanOrEqual", "Maior ou igual a"], ["lessThanOrEqual", "Menor ou igual a"]], atual?.operador ?? "between"));
      const paraTela = (f: string | undefined): string => {
        if (f === undefined) return "";
        const itens = /^"([\s\S]*)"$/.exec(f);
        if (itens) return itens[1]!.replace(/""/g, '"').split(",").join("; ");
        return f.startsWith("=") ? f : `=${formulaParaTela(f, this.#regiao)}`;
      };
      const f1 = campo("Itens (separados por ;) ou intervalo, ex.: =$A$1:$A$5", input(paraTela(atual?.formula1)));
      const f2 = campo("Máximo", input(paraTela(atual?.formula2)));
      const erro = campo("Mensagem se o valor não for aceito (opcional)", input(atual?.mensagemErro ?? ""));
      const entrada = campo("Mensagem ao selecionar a célula (opcional)", input(atual?.mensagemEntrada ?? ""));
      const atualizar = (): void => {
        const t = tipo.el.value;
        const usaOp = !["any", "list", "custom"].includes(t);
        op.linha.style.display = usaOp ? "flex" : "none";
        f1.linha.style.display = t === "any" ? "none" : "flex";
        f2.linha.style.display = usaOp && (op.el.value === "between" || op.el.value === "notBetween") ? "flex" : "none";
        f1.linha.firstChild!.textContent = t === "list" ? "Itens (separados por ;) ou intervalo, ex.: =$A$1:$A$5" : t === "custom" ? "Fórmula que deve dar VERDADEIRO, ex.: =A1>0" : usaOp && (op.el.value === "between" || op.el.value === "notBetween") ? "Mínimo" : "Valor";
        erro.linha.style.display = entrada.linha.style.display = t === "any" ? "none" : "flex";
      };
      tipo.el.addEventListener("change", atualizar);
      op.el.addEventListener("change", atualizar);
      atualizar();
      const aviso = document.createElement("div");
      aviso.setAttribute("role", "alert");
      aviso.style.color = "#d13438";
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (texto: string, t: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = t;
        b.textContent = texto;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      caixa.append(titulo, tipo.linha, op.linha, f1.linha, f2.linha, erro.linha, entrada.linha, aviso, botoes);
      fundo.append(caixa);
      const fechar = (x: Validacao | null | undefined): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      };
      /** Texto da tela → fórmula do arquivo: "=A1:A5" vira referência; "10" ou "31/12/2026" vira número. */
      const paraArquivo = (texto: string, t: string): string | null => {
        const x = texto.trim();
        if (x === "") return null;
        if (x.startsWith("=")) return formulaDeTela(x.slice(1), this.#regiao);
        if (t === "list") return `"${x.split(";").map((i) => i.trim()).filter(Boolean).join(",").replace(/"/g, '""')}"`;
        if (t === "date" || t === "time") {
          const it = interpretar(x, this.#regiao);
          return typeof it.valor === "number" ? String(it.valor) : null;
        }
        const n = Number(x.replace(/\./g, "").replace(",", "."));
        return Number.isFinite(n) ? String(n) : null;
      };
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const t = tipo.el.value as Validacao["tipo"];
        if (t === "any") return fechar(null);
        const a1 = paraArquivo(f1.el.value, t);
        const usa2 = f2.linha.style.display !== "none";
        const a2 = usa2 ? paraArquivo(f2.el.value, t) : null;
        if (a1 === null || (usa2 && a2 === null)) {
          aviso.textContent = t === "list" ? "Escreva os itens da lista ou um intervalo." : "Preencha os valores com números, datas ou uma fórmula começando com =.";
          return;
        }
        const nova: Validacao = { intervalos: [{ ...r }], tipo: t, permitirVazio: true, mostrarSeta: true, mostrarErro: true, mostrarEntrada: !!entrada.el.value.trim(), formula1: a1 };
        if (!["list", "custom"].includes(t)) nova.operador = op.el.value;
        if (usa2 && a2 !== null) nova.formula2 = a2;
        if (erro.el.value.trim()) nova.mensagemErro = erro.el.value.trim();
        if (entrada.el.value.trim()) nova.mensagemEntrada = entrada.el.value.trim();
        if (atual?.estiloErro) nova.estiloErro = atual.estiloErro;
        if (atual?.tituloErro) nova.tituloErro = atual.tituloErro;
        if (atual?.tituloEntrada) nova.tituloEntrada = atual.tituloEntrada;
        fechar(nova);
      });
      cancelar.addEventListener("click", () => fechar(undefined));
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(undefined);
      });
      this.#raiz.append(fundo);
      tipo.el.focus();
    });
  }

  // ---- alça de preenchimento

  /** Canto inferior direito da seleção (px sem zoom), onde fica a alça. */
  #posicaoDaAlca(): { x: number; y: number } | null {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!aba || !r || !this.#opcoes.editavel || this.#editando) return null;
    const { x, y } = this.#geo;
    if (r.c2 >= x.length - 1 || r.l2 >= y.length - 1) return null; // coluna ou linha inteira
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const px = this.#lc + x[r.c2 + 1]! - (r.c2 < fc ? 0 : this.#rolagem.scrollLeft / this.#zoom);
    const py = this.#ac + y[r.l2 + 1]! - (r.l2 < fr ? 0 : this.#rolagem.scrollTop / this.#zoom);
    return { x: px, y: py };
  }

  #sobAlca(e: MouseEvent): boolean {
    const a = this.#posicaoDaAlca();
    if (!a) return false;
    const { px, py } = this.#pontoDe(e);
    return Math.abs(px - a.x) <= 5 && Math.abs(py - a.y) <= 5;
  }

  #soltarAlca(): void {
    const a = this.#alca;
    this.#alca = null;
    if (a?.destino) this.#preencherAte(a.origem, a.destino);
    else this.#agendar();
  }

  #preencherAte(origem: Intervalo, destino: { sentido: Sentido; area: Intervalo }): void {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!aba || !p) return;
    this.#sel = { l: Math.min(origem.l1, destino.area.l1), c: Math.min(origem.c1, destino.area.c1) };
    this.#foco = { l: Math.max(origem.l2, destino.area.l2), c: Math.max(origem.c2, destino.area.c2) };
    this.#aplicar("Preencher", mudancasAutoPreencher(p, aba, origem, destino, this.#regiao));
  }

  /** Duplo clique na alça: preenche até onde vai a coluna vizinha. */
  #preencherAteAVizinha(): void {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!aba || !r) return;
    const temDado = (l: number, c: number): boolean => c >= 0 && (aba.celulas.get(chave(l, c))?.texto ?? "") !== "";
    let fim = r.l2;
    for (const c of [r.c1 - 1, r.c2 + 1]) {
      let l = r.l2;
      while (temDado(l + 1, c)) l++;
      fim = Math.max(fim, l);
      if (fim > r.l2) break;
    }
    if (fim > r.l2) this.#preencherAte(r, { sentido: "baixo", area: { ...r, l1: r.l2 + 1, l2: fim } });
  }

  #trocarAba(i: number): void {
    this.#abaAtual = i;
    const aba = this.#aba;
    this.#pintarAbas();
    this.#fecharMenu();
    this.#cancelarEdicao();
    this.#sel = null;
    this.#foco = null;
    this.#graficoSel = null;
    this.#avaliador = null;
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
    let nl = Math.min(LIM_LINHAS, Math.max(aba.linhas + 20, 60, (this.#foco?.l ?? 0) + 20, (this.#sel?.l ?? 0) + 20));
    let nc = Math.min(LIM_COLUNAS, Math.max(aba.colunas + 5, 26, (this.#foco?.c ?? 0) + 5, (this.#sel?.c ?? 0) + 5));
    for (const g of objetosDe(aba)) {
      // a área rolável tem que alcançar o fim de cada gráfico
      const p = posicaoAbsoluta(aba, g);
      const fim = ancoraDePosicao(aba, p.x + g.largura, p.y + g.altura);
      nl = Math.min(LIM_LINHAS, Math.max(nl, fim.l + 3));
      nc = Math.min(LIM_COLUNAS, Math.max(nc, fim.c + 2));
    }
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
    if (e.pointerType === "touch" && this.#moverToque(e)) return;
    const aba = this.#aba;
    if (this.#arrasteGrafico && aba) {
      this.#moverGrafico(e, aba);
      return;
    }
    if (this.#alca) {
      const alvo = this.#alvo(e, true);
      if (alvo) {
        this.#alca.destino = areaDaAlca(this.#alca.origem, alvo.l, alvo.c);
        this.#agendar();
      }
      return;
    }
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
    const sobGrafico = !d && aba && this.#opcoes.editavel ? this.#sobGrafico(e, aba) : null;
    const sobLink = !d && !sobGrafico ? this.#mostrarNotaSob(e) : false;
    this.#rolagem.style.cursor = sobLink && (!this.#opcoes.editavel || e.ctrlKey || e.metaKey) ? "pointer" : d ? (d.tipo === "col" ? "col-resize" : "row-resize") : sobGrafico ? (sobGrafico.modo === "mover" ? "move" : CURSOR_ALCA[sobGrafico.modo]) : aba && this.#botaoSob(e, aba) !== null ? "pointer" : this.#sobAlca(e) ? "crosshair" : "default";
  }

  #soltar(e: PointerEvent): void {
    if (e.pointerType === "touch" && this.#soltarToque(e)) return;
    if (this.#alca) {
      if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
      this.#soltarAlca();
      return;
    }
    if (this.#arrasteGrafico) {
      this.#soltarGrafico(e);
      return;
    }
    if (this.#selecionando) {
      this.#selecionando = false;
      if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
      if (this.#pincel && this.#opcoes.editavel) {
        const estilo = this.#pincel;
        this.#pincel = null;
        this.#formatar({ ...estilo });
      }
      return;
    }
    if (!this.#arraste) return;
    this.#arraste = null;
    if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
  }

  #apertar(e: PointerEvent): void {
    if (e.pointerType === "touch" && this.#apertarToque(e)) return;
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
    if (aba && e.button === 0 && !d && this.#sobSetaLista(e)) {
      e.preventDefault();
      this.#confirmarEdicao();
      this.abrirLista();
      return;
    }
    if (aba && e.button === 0 && !d) {
      const coluna = this.#botaoSob(e, aba);
      if (coluna !== null) {
        e.preventDefault();
        this.#confirmarEdicao();
        this.#abrirFiltro(coluna, e.clientX, e.clientY + 8);
        return;
      }
    }
    if (aba && e.button === 0 && !d && this.#apertarSinalDeGrupo(e, aba)) return;
    if (aba && e.button === 0 && this.#apertarGrafico(e, aba)) return;
    const origem = this.#intervalo;
    if (origem && e.button === 0 && this.#sobAlca(e)) {
      e.preventDefault();
      this.#confirmarEdicao();
      this.#rolagem.focus({ preventScroll: true });
      this.#alca = { origem, destino: null };
      this.#rolagem.setPointerCapture(e.pointerId);
      return;
    }
    if (this.#graficoSel) {
      this.#graficoSel = null;
      this.#agendar();
    }
    this.#clicar(e);
  }

  /** Dedo na tela. Devolve true se tratou sozinho (toque simples, segurar, pinça); false deixa o fluxo do mouse cuidar (divisas, alças, gráficos). */
  #apertarToque(e: PointerEvent): boolean {
    const aba = this.#aba;
    this.#toques.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (this.#toques.size === 2) {
      // dois dedos: pinça
      if (this.#toque?.timer) clearTimeout(this.#toque.timer);
      this.#toque = null;
      const [a, b] = [...this.#toques.values()] as [{ x: number; y: number }, { x: number; y: number }];
      this.#pinca = { dist: Math.max(1, Math.hypot(a.x - b.x, a.y - b.y)), zoom: this.#zoom };
      return true;
    }
    if (this.#toques.size > 2) return true;
    if (!aba || this.#divisaSob(e) || this.#sobSetaLista(e) || this.#botaoSob(e, aba) !== null || this.#sobAlca(e) || this.#sobGrafico(e, aba) || this.#graficoSel) return false;
    const toque = { id: e.pointerId, x: e.clientX, y: e.clientY, rolou: false, evento: e, timer: null as ReturnType<typeof setTimeout> | null };
    // segurar sem mexer: a partir daqui arrastar seleciona um intervalo, em vez de rolar
    toque.timer = setTimeout(() => {
      toque.timer = null;
      if (this.#toque !== toque || toque.rolou) return;
      this.#clicar(toque.evento);
      this.#selecionandoPorToque = true;
      this.#selecionando = true;
      try {
        this.#rolagem.setPointerCapture(toque.id);
      } catch {
        // dedo já saiu: o toque termina como uma seleção simples
      }
      if (typeof navigator.vibrate === "function") navigator.vibrate(15);
    }, 450);
    this.#toque = toque;
    return true;
  }

  /** Dedo andou: rola (o navegador cuida), seleciona (se estava segurando) ou muda o zoom (dois dedos). */
  #moverToque(e: PointerEvent): boolean {
    if (this.#toques.has(e.pointerId)) this.#toques.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (this.#pinca && this.#toques.size === 2) {
      const [a, b] = [...this.#toques.values()] as [{ x: number; y: number }, { x: number; y: number }];
      this.definirZoom(this.#pinca.zoom * (Math.hypot(a.x - b.x, a.y - b.y) / this.#pinca.dist));
      return true;
    }
    const t = this.#toque;
    if (t && t.id === e.pointerId && !this.#selecionandoPorToque && Math.hypot(e.clientX - t.x, e.clientY - t.y) > 8) {
      t.rolou = true;
      if (t.timer) clearTimeout(t.timer);
      t.timer = null;
    }
    return false;
  }

  /** Dedo levantado. Devolve true se era um toque tratado aqui. */
  #soltarToque(e: PointerEvent): boolean {
    this.#toques.delete(e.pointerId);
    if (this.#pinca) {
      if (this.#toques.size < 2) this.#pinca = null;
      return true;
    }
    const t = this.#toque;
    if (!t || t.id !== e.pointerId) return false;
    if (t.timer) clearTimeout(t.timer);
    this.#toque = null;
    if (this.#selecionandoPorToque) {
      this.#selecionandoPorToque = false;
      return false; // o fim da seleção é o mesmo do mouse
    }
    if (t.rolou) return true;
    // toque simples: seleciona; o segundo toque na mesma célula edita
    this.#clicar(t.evento);
    this.#selecionando = false;
    const a = this.#sel;
    const agora = Date.now();
    if (a && this.#ultimoToque && agora - this.#ultimoToque.t < 350 && this.#ultimoToque.l === a.l && this.#ultimoToque.c === a.c) {
      this.#ultimoToque = null;
      this.#duploToqueEm = agora;
      if (this.#opcoes.editavel && this.#alvo(t.evento)?.zona === "celula") this.#iniciarEdicao();
    } else this.#ultimoToque = a ? { t: agora, l: a.l, c: a.c } : null;
    return true;
  }

  #cancelarToque(e: PointerEvent): void {
    if (e.pointerType !== "touch") return;
    this.#toques.delete(e.pointerId);
    if (this.#toques.size < 2) this.#pinca = null;
    if (this.#toque?.id === e.pointerId) {
      if (this.#toque.timer) clearTimeout(this.#toque.timer);
      this.#toque = null;
    }
    if (this.#selecionandoPorToque) {
      this.#selecionandoPorToque = false;
      this.#selecionando = false;
    }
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
    this.#guardarCopia(texto);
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
    this.#comAbas(() => {
      this.#historico.executar(c);
      return c;
    });
  }

  /** Executa algo que pode mexer nas abas e mantém a tela na aba certa. */
  #comAbas(acao: () => Comando | boolean | null): void {
    const mostrada = this.#aba;
    const assinatura = (): string | undefined => this.#planilha?.abas.map((a) => `${a.nome}${a.oculta ? "\u0001" : ""}`).join("\0");
    const antes = assinatura();
    const feito = acao();
    if (!feito) return;
    const mudouAbas = assinatura() !== antes;
    if (mudouAbas) this.#sincronizarAbas(mostrada);
    // comando que só mexe em células diz quais: recalcula só o que depende delas
    this.#aposMudanca(!mudouAbas && typeof feito === "object" ? feito.afetadas : undefined);
  }

  #aposMudanca(mudadas?: Array<{ aba: Aba; chaves: string[] }>): void {
    this.#avaliador = null;
    if (this.#planilha) recalcular(this.#planilha, { regiao: this.#regiao, ...(mudadas ? { mudadas } : {}) });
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
    this.#comAbas(() => this.#historico.desfazer());
  }

  refazer(): void {
    if (!this.#opcoes.editavel) return;
    this.#cancelarEdicao();
    this.#comAbas(() => this.#historico.refazer());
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

  /** "Classificação personalizada": até 3 critérios, com ou sem linha de cabeçalho. */
  async classificarPersonalizado(): Promise<void> {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    const ativa = this.#sel;
    if (!this.#opcoes.editavel || !aba || !r || !ativa) return;
    const unica = r.l1 === r.l2 && r.c1 === r.c2;
    let area = unica ? regiaoAtual(aba, ativa) : r;
    // cabeçalho: a 1ª linha é texto e a 2ª não é só texto (mesmo palpite do Excel)
    const p = this.#planilha;
    const palpite = pareceCabecalho(aba, area, (e) => !!p?.estilos[e]?.negrito);
    const escolha = await this.#dialogoOrdem(area, palpite, ativa.c);
    if (!escolha) return;
    if (escolha.cabecalho) area = { ...area, l1: area.l1 + 1 };
    if (area.l2 <= area.l1) return;
    const m = mudancasOrdenarPor(aba, area, escolha.niveis);
    if (!m.length && aba.mesclagens.some((x) => x.l1 <= area.l2 && x.l2 >= area.l1 && x.c1 <= area.c2 && x.c2 >= area.c1)) {
      void this.#escolher("Classificar", "Não dá para classificar um intervalo com células mescladas. Desfaça a mesclagem e tente de novo.", ["OK"]);
      return;
    }
    this.#aplicar("Classificar", m);
  }

  #dialogoOrdem(area: Intervalo, cabecalho: boolean, colAtiva: number): Promise<{ cabecalho: boolean; niveis: NivelOrdem[] } | null> {
    const aba = this.#aba!;
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Classificação personalizada");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "400px", maxWidth: "92%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const estilo = { padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit" };
      const titulo = document.createElement("strong");
      titulo.textContent = "Classificação personalizada";
      const rotCab = document.createElement("label");
      const cab = document.createElement("input");
      cab.type = "checkbox";
      cab.checked = cabecalho;
      rotCab.append(cab, " Meus dados têm cabeçalho");
      Object.assign(rotCab.style, { display: "flex", gap: "6px", alignItems: "center" });
      const nomes = (): Array<[string, string]> => {
        const saida: Array<[string, string]> = [];
        for (let c = area.c1; c <= area.c2; c++) {
          const t = cab.checked ? aba.celulas.get(chave(area.l1, c))?.texto : "";
          saida.push([String(c), t ? `${t} (coluna ${indiceParaColuna(c)})` : `Coluna ${indiceParaColuna(c)}`]);
        }
        return saida;
      };
      const niveis: Array<{ col: HTMLSelectElement; ordem: HTMLSelectElement }> = [];
      const listaNiveis = document.createElement("div");
      Object.assign(listaNiveis.style, { display: "flex", flexDirection: "column", gap: "6px" });
      const preencherColunas = (s: HTMLSelectElement, vazio: boolean): void => {
        const atual = s.value;
        s.replaceChildren();
        if (vazio) s.append(new Option("(nenhum)", ""));
        for (const [val, t] of nomes()) s.append(new Option(t, val));
        if (atual !== undefined && [...Array.from(s.options)].some((o) => o.value === atual)) s.value = atual;
      };
      ["Classificar por", "Depois por", "Depois por"].forEach((rotulo, k) => {
        const linha = document.createElement("div");
        Object.assign(linha.style, { display: "grid", gridTemplateColumns: "90px 1fr 110px", gap: "6px", alignItems: "center" });
        const r = document.createElement("span");
        r.textContent = rotulo;
        const col = document.createElement("select");
        col.setAttribute("aria-label", `${rotulo} (${k + 1})`);
        Object.assign(col.style, estilo);
        preencherColunas(col, k > 0);
        if (k === 0) col.value = String(colAtiva >= area.c1 && colAtiva <= area.c2 ? colAtiva : area.c1);
        const ordem = document.createElement("select");
        ordem.setAttribute("aria-label", `Ordem (${k + 1})`);
        Object.assign(ordem.style, estilo);
        ordem.append(new Option("A → Z", "1"), new Option("Z → A", "0"));
        for (const s of [col, ordem]) for (const o of Array.from(s.options)) Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
        linha.append(r, col, ordem);
        listaNiveis.append(linha);
        niveis.push({ col, ordem });
      });
      cab.addEventListener("change", () => niveis.forEach((n, k) => preencherColunas(n.col, k > 0)));
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (texto: string, t: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = t;
        b.textContent = texto;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      caixa.append(titulo, rotCab, listaNiveis, botoes);
      fundo.append(caixa);
      const fechar = (x: { cabecalho: boolean; niveis: NivelOrdem[] } | null): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      };
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const vistos = new Set<number>();
        const lista: NivelOrdem[] = [];
        for (const n of niveis) {
          if (n.col.value === "") continue;
          const c = Number(n.col.value);
          if (vistos.has(c)) continue;
          vistos.add(c);
          lista.push({ c, crescente: n.ordem.value === "1" });
        }
        fechar({ cabecalho: cab.checked, niveis: lista });
      });
      cancelar.addEventListener("click", () => fechar(null));
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(null);
      });
      this.#raiz.append(fundo);
      niveis[0]!.col.focus();
    });
  }

  #preencher(sentido: "baixo" | "direita"): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!this.#opcoes.editavel || !aba || !r) return;
    this.#aplicar("Preencher", mudancasPreencher(aba, r, sentido));
  }

  #limpar(modo: "tudo" | "conteudo" | "formatos"): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    if (!this.#opcoes.editavel || !aba || !p || !r) return;
    if (modo === "conteudo") this.#limparSelecao();
    else if (modo === "formatos") this.#aplicar("Limpar formatos", mudancasLimparFormato(p, aba, r, this.#regiao));
    else this.#aplicar("Limpar tudo", celulasDoIntervalo(r).filter(([l, c]) => aba.celulas.has(chave(l, c))).map(([l, c]) => mudancaRemover(aba, l, c)));
  }

  async #colarDaAreaDeTransferencia(): Promise<void> {
    try {
      const t = await navigator.clipboard.readText();
      if (t) this.#colarCom(t, "tudo");
    } catch {
      /* o navegador não deixou ler a área de transferência: use Ctrl+V */
    }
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
    if (acao === "inserirLinha") this.#executar(inserirLinhas(aba, r.l1, Math.min(nl, 1000), this.#planilha ?? undefined));
    else if (acao === "excluirLinha") this.#executar(excluirLinhas(aba, r.l1, Math.min(nl, 1000), this.#planilha ?? undefined));
    else if (acao === "inserirColuna") this.#executar(inserirColunas(aba, r.c1, Math.min(nc, 100), this.#planilha ?? undefined));
    else this.#executar(excluirColunas(aba, r.c1, Math.min(nc, 100), this.#planilha ?? undefined));
  }

  /** Gera os bytes de um .xlsx com o estado atual. */
  /** Bytes do arquivo: .xlsx, ou CSV/TSV da aba atual se `formato` pedir (ou se foi aberto um CSV/TSV). */
  exportar(formato: "xlsx" | "csv" | "tsv" = formatoDeGravacao(this.#nomeDoArquivo)): Uint8Array {
    if (!this.#planilha) throw new Error("Nenhuma planilha aberta.");
    this.#confirmarEdicao();
    if (formato !== "xlsx" && this.#aba) return escreverCsv(this.#aba, this.#regiao, formato === "tsv" ? "\t" : undefined);
    return escreverXlsx(this.#planilha);
  }

  /** Nome para salvar: o das opções, o do arquivo aberto (formatos só de leitura viram .xlsx) ou "planilha.xlsx". */
  get #nomeDoArquivo(): string {
    const nome = this.#opcoes.nomeDoArquivo ?? this.#nomeAberto ?? "planilha.xlsx";
    const formato = formatoDeGravacao(nome);
    return formato === "xlsx" && !/\.(xlsx|xlsm)$/i.test(nome) ? `${nome.replace(/\.[^.\\/]*$/, "")}.xlsx` : nome;
  }

  /** Salva: chama `aoSalvar` (se houver) ou baixa o arquivo pelo navegador. */
  salvar(): void {
    if (!this.#planilha) return;
    const nome = this.#nomeDoArquivo;
    const formato = formatoDeGravacao(nome);
    const bytes = this.exportar(formato);
    if (this.#opcoes.aoSalvar) {
      this.#opcoes.aoSalvar(bytes, nome);
      return;
    }
    const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: formato === "xlsx" ? "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" : formato === "csv" ? "text/csv" : "text/tab-separated-values" }));
    const a = document.createElement("a");
    a.href = url;
    a.download = nome;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  #acoesDeEdicao(): AcoesEdicao {
    return {
      pagina: (acao) => (acao === "cabecalho" ? void this.editarCabecalhoRodape() : acao === "margens" ? void this.editarMargensEPapel() : this.configurarImpressao(acao)),
      desfazer: () => this.desfazer(),
      refazer: () => this.refazer(),
      salvar: () => this.salvar(),
      alternar: (campo) => this.#alternar(campo),
      tamanho: (n) => this.#formatar({ tamanho: n }),
      corFonte: (c) => this.#formatar({ cor: c, corAutomatica: false }),
      corFundo: (c) => this.#formatar({ fundo: c }),
      alinharH: (h) => this.#formatar({ alinhamentoH: h }),
      quebra: () => this.#formatar({ quebra: !this.#estiloAtivo()?.quebra }),
      recuo: (delta) => {
        const e = this.#estiloAtivo();
        const n = Math.max(0, Math.min(15, (e?.recuo ?? 0) + delta));
        // como o Excel: recuar um texto "geral" o alinha à esquerda
        this.#formatar({ recuo: n || undefined, ...(n > 0 && (!e || e.alinhamentoH === "general") ? { alinhamentoH: "left" as const } : {}) });
      },
      orientar: (graus) => {
        this.#formatar({ rotacao: graus || undefined });
        if (graus) this.#crescerLinhasParaTextoInclinado();
      },
      grupo: (acao) => {
        if (typeof acao === "object") this.mostrarNivelDeGrupo(acao.nivel, acao.n);
        else if (acao.startsWith("agrupar")) this.agrupar(acao === "agruparLinhas" ? "linhas" : "colunas");
        else this.desagrupar(acao === "desagruparLinhas" ? "linhas" : "colunas");
      },
      niveisDeGrupo: () => ({ linhas: this.#aba ? nivelMaximo(this.#aba, "linhas") : 0, colunas: this.#aba ? nivelMaximo(this.#aba, "colunas") : 0 }),
      formato: (cod) => this.#formatar({ formato: cod }),
      estiloPronto: (nome) => {
        const a = ajusteDoEstiloPronto(nome);
        if (a) this.#formatar(a);
      },
      mesclar: () => this.#mesclarOuDesfazer(),
      bordas: (t) => {
        const aba = this.#aba;
        const p = this.#planilha;
        const r = this.#intervaloUtil();
        if (aba && p && r) this.#aplicar("Bordas", mudancasBordas(p, aba, r, t, this.#regiao));
      },
      estrutura: (a) => this.#estrutura(a),
      limpar: (modo) => this.#limpar(modo),
      colar: () => void this.#colarDaAreaDeTransferencia(),
      recortar: () => {
        void this.copiarSelecao().then(() => this.#limparSelecao());
      },
      pincel: () => {
        this.#pincel = this.#pincel ? null : (this.#estiloAtivo() ?? null);
        this.#atualizarFaixa();
      },
      fonte: (nome) => {
        this.#formatar({ fonte: nome });
        this.#carregarFontes([nome]);
      },
      fontesDoComputador: () => void this.usarFontesDoComputador(),
      tamanhoPasso: (d) => {
        const atual = this.#estiloAtivo()?.tamanho ?? 11;
        const lista = TAMANHOS_DA_FAIXA;
        const prox = d > 0 ? lista.find((n) => n > atual) : [...lista].reverse().find((n) => n < atual);
        if (prox !== undefined) this.#formatar({ tamanho: prox });
      },
      alinharV: (a) => this.#formatar({ alinhamentoV: a }),
      casas: (d) => {
        const atual = this.#estiloAtivo()?.formato ?? "General";
        this.#formatar({ formato: ajustarCasasDecimais(atual, d) });
      },
      autoSoma: () => {
        const aba = this.#aba;
        const p = this.#planilha;
        const r = this.#intervaloUtil();
        if (aba && p && r) this.#aplicar("Soma automática", mudancasAutoSoma(p, aba, r, this.#regiao));
      },
      ordenar: (cresc) => this.#ordenar(cresc),
      ordenarPersonalizado: () => void this.classificarPersonalizado(),
      grafico: (tipo) => void this.inserirGrafico(tipo),
      filtro: () => this.alternarFiltro(),
      validacao: () => void this.editarValidacao(),
      nomes: () => void this.gerenciarNomes(),
      tabela: (acao) => this.tabela(acao),
      comentario: () => void this.editarComentario(),
      link: () => void this.editarLink(),
      estadoTabela: () => this.#estadoTabela(),
      limparValidacao: () => this.limparValidacao(),
      localizar: (substituir) => this.abrirLocalizar(substituir),
      imagem: () => this.#escolherImagem(),
      condicional: (tipo) => void this.formatarCondicional(tipo),
      limparCondicional: (escopo) => this.limparCondicionais(escopo),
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
      fonte: e?.fonte ?? "Calibri",
      fontesLocais: this.#fontesLocais,
      acessoAsFontes: !podeLerFontesDoComputador() ? "indisponivel" : this.#fontesLocais.length ? "liberado" : this.#fontesNegadas ? "negado" : "pedir",
      tamanho: e?.tamanho ?? 11,
      alinhamentoH: e?.alinhamentoH ?? "general",
      alinhamentoV: e?.alinhamentoV ?? "bottom",
      pincelAtivo: this.#pincel !== null,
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
      if (t === "p" && !e.shiftKey) {
        e.preventDefault();
        this.imprimir();
        return;
      }
      if (t === "f" || (ed && t === "h")) {
        e.preventDefault();
        this.abrirLocalizar(t === "h");
        return;
      }
      if (ed && !e.shiftKey && t === "k") {
        e.preventDefault();
        void this.editarLink();
        return;
      }
      if (ed && !e.shiftKey && (t === "t" || t === "l")) {
        e.preventDefault();
        this.tabela("criar");
        return;
      }
      if (ed && e.shiftKey && t === "l") {
        e.preventDefault();
        this.alternarFiltro();
        return;
      }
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
    if (e.altKey && k === "ArrowDown" && this.#regraDaLista()) {
      e.preventDefault();
      this.abrirLista();
      return;
    }
    if (k === "ArrowUp" || k === "ArrowDown" || k === "ArrowLeft" || k === "ArrowRight") {
      e.preventDefault();
      const base = e.shiftKey ? (this.#foco ?? this.#sel!) : this.#sel!;
      this.#irPara(this.#moverDe(base, k, ctrl, !e.shiftKey), e.shiftKey);
      return;
    }
    if (this.#graficoSel && ed && (k === "Delete" || k === "Backspace")) {
      e.preventDefault();
      this.#apagarGrafico();
      return;
    }
    if (this.#graficoSel && k === "Escape") {
      this.#graficoSel = null;
      this.#agendar();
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
    } else if (ed && k === "F3" && e.ctrlKey) {
      e.preventDefault();
      void this.gerenciarNomes();
    } else if (ed && k === "F2" && e.shiftKey) {
      e.preventDefault();
      void this.editarComentario();
    } else if (ed && k === "F2") {
      e.preventDefault();
      this.#iniciarEdicao();
    } else if (ed && (k === "Delete" || k === "Backspace")) {
      e.preventDefault();
      if (this.#graficoSel) this.#apagarGrafico();
      else this.#limparSelecao();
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
    if (cel.formula !== undefined) return `=${formulaParaTela(cel.formula, this.#regiao)}`;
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
    st.font = `${(est?.tamanho ?? 11) * PX * z}px ${pilhaDeFonte(est?.fonte ?? "Calibri")}`;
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
    if (texto !== ed.inicial) {
      const m = mudancaTexto(p, aba, ed.l, ed.c, texto, this.#regiao);
      const regra = this.#regraQueBarra(ed.l, ed.c, m);
      if (regra) {
        void this.#avisarInvalido(regra, ed.l, ed.c, m, texto);
        return;
      }
      this.#aplicar("Editar célula", [m]);
    }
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
    this.#guardarCopia(texto);
    e.preventDefault();
    if (cortar && this.#opcoes.editavel) this.#limparSelecao();
  }

  #aoColar(e: ClipboardEvent): void {
    if (!this.#opcoes.editavel || this.#editando) return;
    const t = e.clipboardData?.getData("text/plain") ?? "";
    if (t === "") return;
    e.preventDefault();
    this.#colarCom(t, "tudo");
  }

  /** Botão direito numa célula (ao editar): copiar, colar, colar especial, estrutura, limpar, nota e link. */
  #menuDeCelula(e: MouseEvent): void {
    if (!this.#opcoes.editavel || !this.#aba) return;
    const alvo = this.#alvo(e as PointerEvent);
    if (!alvo || alvo.zona !== "celula") return;
    e.preventDefault();
    this.#confirmarEdicao();
    const r = this.#intervalo;
    if (!r || alvo.l < r.l1 || alvo.l > r.l2 || alvo.c < r.c1 || alvo.c > r.c2) {
      this.#sel = { l: alvo.l, c: alvo.c };
      this.#foco = { l: alvo.l, c: alvo.c };
      this.#aoMudarSelecao();
    }
    this.#rolagem.focus({ preventScroll: true });
    const itens: Array<[string, () => void]> = [
      ["Recortar", () => void this.copiarSelecao().then(() => this.#limparSelecao())],
      ["Copiar", () => void this.copiarSelecao()],
      ["Colar", () => void this.#colarDaAreaDeTransferencia()],
      ["Colar só valores", () => void this.colarEspecial("valores")],
      ["Colar só fórmulas", () => void this.colarEspecial("formulas")],
      ["Colar só formatos", () => void this.colarEspecial("formatos")],
      ["Inserir linha", () => this.#estrutura("inserirLinha")],
      ["Inserir coluna", () => this.#estrutura("inserirColuna")],
      ["Excluir linha", () => this.#estrutura("excluirLinha")],
      ["Excluir coluna", () => this.#estrutura("excluirColuna")],
      ["Limpar conteúdo", () => this.#limpar("conteudo")],
      ["Nota…", () => void this.editarComentario()],
      ["Link…", () => void this.editarLink()],
    ];
    // depois da ação o foco volta para a grade (Ctrl+Z, setas etc. continuam valendo)
    this.#abrirMenu(e.clientX, e.clientY, itens.map(([t, f]) => [t, () => { f(); this.#rolagem.focus({ preventScroll: true }); }] as [string, () => void]));
  }

  /** Guarda as células copiadas (com fórmulas e formatos) para colar dentro da própria planilha. */
  #guardarCopia(texto: string): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    this.#copia = aba && r ? { texto, dados: copiarCelulas(aba, r) } : null;
  }

  /** Se o texto é o que copiamos daqui, cola as células (fórmulas e formatos); senão cola o texto. */
  #colarCom(texto: string, modo: ModoDeColar): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    const copia = this.#copia;
    if (!copia || copia.texto !== texto || !this.#opcoes.editavel || !aba || !p || !r) {
      if (modo !== "formatos") this.colarTexto(texto);
      return;
    }
    const ms = mudancasColar(p, aba, copia.dados, r, modo, this.#regiao);
    if (!ms.length) return;
    this.#aplicar(modo === "tudo" ? "Colar" : "Colar especial", ms);
    const nl = copia.dados.celulas.length;
    const nc = copia.dados.celulas[0]?.length ?? 0;
    const unica = nl === 1 && nc === 1;
    this.#sel = { l: r.l1, c: r.c1 };
    this.#foco = unica ? { l: r.l2, c: r.c2 } : { l: r.l1 + nl - 1, c: r.c1 + nc - 1 };
    this.#aoMudarSelecao();
  }

  /** Colar especial: `valores`, `formulas` ou `formatos` do que foi copiado; `tudo` é o colar comum. */
  async colarEspecial(modo: ModoDeColar): Promise<void> {
    try {
      const t = await navigator.clipboard.readText();
      if (t) this.#colarCom(t, modo);
    } catch {
      /* o navegador não deixou ler a área de transferência */
    }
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
    if (this.#sobAlca(e)) {
      this.#preencherAteAVizinha();
      return;
    }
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
    if (alvo.zona === "celula" && e.button === 0 && (!this.#opcoes.editavel || e.ctrlKey || e.metaKey)) {
      const link = this.#linkEm(alvo.l, alvo.c);
      if (link) {
        this.abrirLink(link);
        return;
      }
    }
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
    if (this.#selecionando) {
      try {
        this.#rolagem.setPointerCapture(e.pointerId);
      } catch {
        // dedo já levantado (toque simples): nada a capturar
      }
    }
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
    this.#mostrarMensagemDeEntrada();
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

  /** "B3, 1.234,50. Fórmula =SOMA(A1:A2). Nota de Ana: ..." — o que o leitor de tela fala ao mudar de célula. */
  #descreverCelula(): string {
    const aba = this.#aba;
    const a = this.#sel;
    if (!aba || !a) return "";
    const cel = aba.celulas.get(chave(a.l, a.c));
    const end = `${indiceParaColuna(a.c)}${a.l + 1}`;
    const partes = [end, cel && (cel.texto || cel.formula !== undefined) ? cel.texto || "vazia" : "vazia"];
    if (cel?.formula !== undefined) partes.push(`fórmula =${formulaParaTela(cel.formula, this.#regiao)}`);
    const nota = aba.comentarios?.get(chave(a.l, a.c));
    if (nota) partes.push(`nota${nota.autor ? ` de ${nota.autor}` : ""}: ${nota.texto}`);
    if (aba.links?.get(chave(a.l, a.c))) partes.push("link");
    if (aba.validacoes && validacaoDaCelula(aba, a.l, a.c)?.tipo === "list") partes.push("lista suspensa, Alt mais seta para baixo");
    const r = this.#intervalo;
    if (r && (r.l1 !== r.l2 || r.c1 !== r.c2)) partes.push(`seleção ${indiceParaColuna(r.c1)}${r.l1 + 1} a ${indiceParaColuna(r.c2)}${r.l2 + 1}`);
    return partes.join(". ");
  }

  #atualizarBarra(): void {
    this.#atualizarFaixa();
    const texto = this.#descreverCelula();
    if (texto !== this.#ultimoAnuncio) {
      this.#ultimoAnuncio = texto;
      this.#anuncio.textContent = texto;
    }
    const aba = this.#aba;
    if (!this.#sel || !aba) {
      this.#endereco.value = "";
      this.#conteudo.value = "";
      return;
    }
    const r = this.#intervalo;
    const ini = `${indiceParaColuna(this.#sel.c)}${this.#sel.l + 1}`;
    this.#endereco.value = r && (r.l1 !== r.l2 || r.c1 !== r.c2) && !(this.#foco === null) && r.l2 < 99_000 && r.c2 < 900 ? `${indiceParaColuna(r.c1)}${r.l1 + 1}:${indiceParaColuna(r.c2)}${r.l2 + 1}` : ini;
    this.#conteudo.value = this.#textoParaEditar(this.#sel.l, this.#sel.c);
  }

  /** Enter na barra de fórmulas: grava na célula ativa. */
  #confirmarBarra(): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const a = this.#sel;
    if (!this.#opcoes.editavel || !aba || !p || !a) return;
    const texto = this.#conteudo.value;
    if (texto !== this.#textoParaEditar(a.l, a.c)) {
      const m = mudancaTexto(p, aba, a.l, a.c, texto, this.#regiao);
      const regra = this.#regraQueBarra(a.l, a.c, m);
      if (regra) {
        void this.#avisarInvalido(regra, a.l, a.c, m, texto);
        return;
      }
      this.#aplicar("Editar célula", [m]);
    }
    this.#rolagem.focus({ preventScroll: true });
    this.#irPara(this.#moverDe(a, "ArrowDown", false, true), false);
  }

  #cancelarBarra(): void {
    this.#atualizarBarra();
    this.#rolagem.focus({ preventScroll: true });
  }

  /** Define (ou troca) um nome para um intervalo da aba atual; sem `intervalo`, usa a seleção. Devolve o motivo da recusa ou null. */
  definirNome(nome: string, intervalo?: Intervalo, soNestaAba = false): string | null {
    const p = this.#planilha;
    const aba = this.#aba;
    const r = intervalo ?? this.#intervaloUtil();
    if (!p || !aba || !r || !this.#opcoes.editavel) return "Não dá para definir nomes agora.";
    const erro = erroDoNomeDefinido(nome);
    if (erro) return erro;
    this.#executar(comandoDefinirNome(p, nome, refDoIntervalo(aba, r), soNestaAba ? aba : null));
    return null;
  }

  /** Como `definirNome`, mas com a referência escrita (ex.: `Dados!$A$1:$B$5`, `1.5`, `SOMA(A1:A3)`), no formato da tela. */
  definirNomeComRef(nome: string, refDaTela: string, soNestaAba = false): string | null {
    const p = this.#planilha;
    if (!p || !this.#opcoes.editavel) return "Não dá para definir nomes agora.";
    const erro = erroDoNomeDefinido(nome);
    if (erro) return erro;
    const ref = formulaDeTela(refDaTela.trim().replace(/^=/, ""), this.#regiao);
    if (!ref) return "A referência não é válida. Exemplos: Dados!$A$1:$B$5, 1,5 ou SOMA(A1:A3).";
    this.#executar(comandoDefinirNome(p, nome, ref, soNestaAba ? this.#aba : null));
    return null;
  }

  /** Janela com todos os nomes: trocar a referência, excluir e criar. Cada mudança entra no histórico (Ctrl+Z). */
  gerenciarNomes(): Promise<void> {
    const p = this.#planilha;
    if (!p || !this.#opcoes.editavel) return Promise.resolve();
    this.#confirmarEdicao();
    return new Promise((fim) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("div");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Gerenciador de nomes");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "640px", maxWidth: "94%", maxHeight: "86%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), boxShadow: "0 10px 30px rgba(0,0,0,.35)", font: "13px system-ui, sans-serif" });
      const estiloCampo = { padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", minWidth: "0" };
      const botao = (texto: string): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = "button";
        b.textContent = texto;
        Object.assign(b.style, { padding: "4px 10px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const aviso = document.createElement("div");
      aviso.setAttribute("role", "alert");
      aviso.style.color = "#d13438";
      const lista = document.createElement("div");
      Object.assign(lista.style, { display: "flex", flexDirection: "column", gap: "6px", overflow: "auto", minHeight: "60px" });
      const aoTeclar = (e: KeyboardEvent): void => {
        if (e.key === "Escape") {
          e.stopPropagation();
          sair();
        }
      };
      // no documento (e não na janela): o foco some quando a lista é redesenhada
      document.addEventListener("keydown", aoTeclar, true);
      const sair = (): void => {
        document.removeEventListener("keydown", aoTeclar, true);
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        fim();
      };
      const desenhar = (): void => {
        lista.replaceChildren();
        const itens = [
          ...(this.#planilha?.abas.flatMap((a) => (a.nomes ?? []).map((x) => ({ ...x, aba: a }))) ?? []),
          ...(this.#planilha?.nomes ?? []).map((x) => ({ ...x, aba: null as Aba | null })),
        ];
        if (!itens.length) {
          const vazio = document.createElement("div");
          vazio.textContent = "Nenhum nome definido ainda. Crie um abaixo ou digite um nome na caixa de nome.";
          vazio.style.opacity = "0.75";
          lista.append(vazio);
        }
        for (const it of itens) {
          const linha = document.createElement("div");
          Object.assign(linha.style, { display: "grid", gridTemplateColumns: "130px 1fr 110px auto auto", gap: "6px", alignItems: "center" });
          const nome = document.createElement("input");
          nome.value = it.nome;
          nome.setAttribute("aria-label", `Nome ${it.nome}`);
          Object.assign(nome.style, estiloCampo, { fontWeight: "600" });
          const ref = document.createElement("input");
          ref.value = formulaParaTela(it.ref, this.#regiao);
          ref.setAttribute("aria-label", `Refere-se a, nome ${it.nome}`);
          Object.assign(ref.style, estiloCampo);
          const escopo = document.createElement("span");
          escopo.textContent = it.aba ? it.aba.nome : "Pasta de trabalho";
          escopo.style.opacity = "0.75";
          escopo.style.overflow = "hidden";
          escopo.style.textOverflow = "ellipsis";
          const salvar = botao("Salvar");
          salvar.addEventListener("click", () => {
            const novoNome = nome.value.trim();
            const mudaNome = novoNome !== it.nome;
            const mudaRef = formulaDeTela(ref.value.trim().replace(/^=/, ""), this.#regiao) !== it.ref;
            if (!mudaNome && !mudaRef) return;
            const alvo = it.aba;
            let erro: string | null = null;
            if (mudaRef && alvo && alvo !== this.#aba) erro = "Para trocar a referência de um nome de outra aba, vá até ela.";
            if (!erro && mudaNome && this.#planilha) {
              erro = erroDeRenomear(this.#planilha, it.nome, novoNome, alvo);
              if (!erro) this.#executar(comandoRenomearNome(this.#planilha, it.nome, novoNome, alvo));
            }
            if (!erro && mudaRef) erro = this.definirNomeComRef(novoNome, ref.value, !!alvo);
            aviso.textContent = erro ?? "";
            if (!erro || mudaNome) desenhar();
          });
          const excluir = botao("Excluir");
          excluir.addEventListener("click", () => {
            const c = this.#planilha ? comandoExcluirNome(this.#planilha, it.nome, it.aba) : null;
            if (c) this.#executar(c);
            aviso.textContent = "";
            desenhar();
          });
          linha.append(nome, ref, escopo, salvar, excluir);
          lista.append(linha);
        }
      };
      // criar
      const novo = document.createElement("form");
      Object.assign(novo.style, { display: "grid", gridTemplateColumns: "130px 1fr 110px auto", gap: "6px", alignItems: "center", borderTop: `1px solid ${v("borda")}`, paddingTop: "10px" });
      const nNome = document.createElement("input");
      nNome.placeholder = "Novo nome";
      nNome.setAttribute("aria-label", "Novo nome");
      const nRef = document.createElement("input");
      nRef.placeholder = "Refere-se a";
      nRef.setAttribute("aria-label", "Refere-se a (novo nome)");
      const sel = this.#intervaloUtil();
      if (sel && this.#aba) nRef.value = formulaParaTela(refDoIntervalo(this.#aba, sel), this.#regiao);
      const nEscopo = document.createElement("select");
      nEscopo.setAttribute("aria-label", "Escopo do novo nome");
      nEscopo.append(new Option("Pasta de trabalho", "pasta"), new Option("Esta aba", "aba"));
      for (const o of Array.from(nEscopo.options)) Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
      for (const el of [nNome, nRef, nEscopo]) Object.assign(el.style, estiloCampo);
      const criar = botao("Criar");
      criar.type = "submit";
      novo.append(nNome, nRef, nEscopo, criar);
      novo.addEventListener("submit", (e) => {
        e.preventDefault();
        const erro = this.definirNomeComRef(nNome.value.trim(), nRef.value, nEscopo.value === "aba");
        aviso.textContent = erro ?? "";
        if (!erro) {
          nNome.value = "";
          desenhar();
        }
      });
      const rodape = document.createElement("div");
      Object.assign(rodape.style, { display: "flex", justifyContent: "flex-end" });
      const fechar = botao("Fechar");
      fechar.addEventListener("click", sair);
      rodape.append(fechar);
      const titulo = document.createElement("strong");
      titulo.textContent = "Gerenciador de nomes";
      caixa.append(titulo, lista, aviso, novo, rodape);
      fundo.append(caixa);
      fundo.addEventListener("pointerdown", (e) => e.target === fundo && sair());
      desenhar();
      this.#raiz.append(fundo);
      nNome.focus();
    });
  }

  excluirNome(nome: string): boolean {
    const p = this.#planilha;
    const c = p && this.#opcoes.editavel ? comandoExcluirNome(p, nome, this.#aba) : null;
    if (!c) return false;
    this.#executar(c);
    return true;
  }

  /** Os nomes que valem na aba atual (os da aba primeiro). */
  get nomes(): Array<{ nome: string; ref: string; escopo: "aba" | "pasta" }> {
    return [
      ...(this.#aba?.nomes ?? []).map((x) => ({ ...x, escopo: "aba" as const })),
      ...(this.#planilha?.nomes ?? []).map((x) => ({ ...x, escopo: "pasta" as const })),
    ];
  }

  /** Caixa de nome: "B7", "A1:C5", um nome definido (vai até ele) ou um nome novo (define para a seleção). */
  #irParaEndereco(texto: string): void {
    const t = texto.trim().replace(/\$/g, "");
    const p = this.#planilha;
    if (p && /^[A-Za-zÀ-ÿ_\\][\wÀ-ÿ.\\]*$/.test(t) && !/^[A-Za-z]{1,3}\d{1,7}$/.test(t)) {
      const d = acharNome(p, t, this.#aba) ? destinoDoNome(p, t, this.#aba) : null;
      if (d) {
        if (p.abas[d.aba] !== this.#aba && !p.abas[d.aba]!.oculta) this.#trocarAba(d.aba);
        this.#sel = { l: d.intervalo.l1, c: d.intervalo.c1 };
        this.#foco = { l: d.intervalo.l2, c: d.intervalo.c2 };
        this.#rolagem.focus({ preventScroll: true });
        this.#aoMudarSelecao();
        return;
      }
      if (this.#opcoes.editavel && !acharNome(p, t, this.#aba) && !erroDoNomeDefinido(t)) {
        this.definirNome(t);
        this.#atualizarBarra();
        this.#rolagem.focus({ preventScroll: true });
        return;
      }
    }
    if (!/^[A-Za-z]{1,3}\d{1,7}(:[A-Za-z]{1,3}\d{1,7})?$/.test(t)) {
      this.#atualizarBarra();
      return;
    }
    const [a, b] = t.split(":") as [string, string?];
    const i = lerReferencia(a);
    const f = lerReferencia(b ?? a);
    this.#sel = { l: Math.min(i.l, LIM_LINHAS - 1), c: Math.min(i.c, LIM_COLUNAS - 1) };
    this.#foco = { l: Math.min(f.l, LIM_LINHAS - 1), c: Math.min(f.c, LIM_COLUNAS - 1) };
    this.#rolagem.focus({ preventScroll: true });
    this.#aoMudarSelecao();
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

    this.#desenharGraficos(ctx, aba, planilha);

    // linhas de separação dos painéis congelados
    ctx.strokeStyle = this.#t.separador;
    ctx.lineWidth = 1;
    if (fc > 0) this.#linha(ctx, this.#lc + x[fc]!, this.#ac, this.#lc + x[fc]!, h);
    if (fr > 0) this.#linha(ctx, this.#lc, this.#ac + y[fr]!, w, this.#ac + y[fr]!);

    if (this.#cabecalhos) this.#desenharCabecalhos(ctx, aba, w, h, fx, fy, colIni, colFim, linIni, linFim, fc, fr);
    this.#desenharFiltro(ctx, aba);
    this.#desenharSelecao(ctx, aba, fx, fy);
    this.#desenharSetaLista(ctx);
  }

  #linha(ctx: CanvasRenderingContext2D, x1: number, y1: number, x2: number, y2: number): void {
    ctx.beginPath();
    ctx.moveTo(Math.round(x1) + 0.5, Math.round(y1) + 0.5);
    ctx.lineTo(Math.round(x2) + 0.5, Math.round(y2) + 0.5);
    ctx.stroke();
  }

  /** Efeito de tabelas e formatação condicional por célula (o mesmo na tela e na impressão). */
  #criarEfeito(aba: Aba, estilos: Estilo[]): (l: number, c: number) => Efeito | null {
    const planilha = this.#planilha;
    const avaliar = aba.condicionais?.length && planilha ? (this.#avaliador ??= criarAvaliador(planilha, this.#abaAtual, this.#regiao)) : null;
    const tabelas = aba.tabelas?.length ? aba.tabelas : null;
    const cacheEf = new Map<string, Efeito | null>();
    return (l: number, c: number): Efeito | null => {
      if (!tabelas) return avaliar ? avaliar(l, c) : null;
      const k = chave(l, c);
      if (cacheEf.has(k)) return cacheEf.get(k)!;
      const cond = avaliar ? avaliar(l, c) : null;
      let t: EstiloCondicional | null = null;
      for (const tb of tabelas) if ((t = efeitoDaTabela(tb, l, c, planilha?.tema))) break;
      let r: Efeito | null = cond;
      if (t) {
        // o que a própria célula define vale mais que o estilo da tabela; a formatação condicional vale mais que os dois
        const est = estilos[aba.celulas.get(k)?.estilo ?? -1];
        const base: Efeito = { ...t };
        if (est?.fundo) delete base.fundo;
        if (est && !est.corAutomatica) delete base.cor;
        if (est?.negrito) delete base.negrito;
        if (t.bordas) {
          const b = { ...t.bordas };
          for (const lado of ["esq", "dir", "cima", "baixo"] as const) if (est?.bordas[lado]) delete b[lado];
          base.bordas = b;
        }
        r = cond ? { ...base, ...cond, bordas: { ...base.bordas, ...cond.bordas } } : base;
      }
      cacheEf.set(k, r);
      return r;
    };
  }

  /** Gráficos (desenhados em claro, em canvas) e imagens da aba, prontos como `<img>` para a impressão. */
  #objetosParaImprimir(aba: Aba, p: Planilha): ObjetoImpresso[] {
    const saida: ObjetoImpresso[] = [];
    const cores = { fundo: "#ffffff", texto: "#222222", grade: "#dddddd", borda: "#cccccc" };
    const fmt = (n: number): string => String(Math.round(n * 100) / 100).replace(".", this.#regiao.decimal);
    for (const g of objetosDe(aba)) {
      try {
        if (g.tipo === "imagem") {
          if (!/^image\/(png|jpe?g|gif|webp|bmp|svg\+xml)$/.test(g.mime)) continue;
          let bin = "";
          for (let i = 0; i < g.dados.length; i += 0x8000) bin += String.fromCharCode(...g.dados.subarray(i, i + 0x8000));
          saida.push({ l: g.l, c: g.c, dx: g.dx, dy: g.dy, largura: g.largura, altura: g.altura, src: `data:${g.mime};base64,${btoa(bin)}` });
          continue;
        }
        const tela = document.createElement("canvas");
        const k = 2; // 2x para sair nítido no papel
        tela.width = Math.max(1, Math.round(g.largura * k));
        tela.height = Math.max(1, Math.round(g.altura * k));
        const cx = tela.getContext("2d");
        if (!cx) continue;
        cx.scale(k, k);
        desenharGrafico(cx, g, dadosDoGrafico(p, this.#abaAtual, g), { x: 0, y: 0, w: g.largura, h: g.altura }, cores, fmt);
        saida.push({ l: g.l, c: g.c, dx: g.dx, dy: g.dy, largura: g.largura, altura: g.altura, src: tela.toDataURL("image/png") });
      } catch {
        // um gráfico que não desenha não impede a impressão do resto
      }
    }
    return saida;
  }

  /** Como o Excel: ao inclinar ou empilhar o texto, a linha cresce o bastante para ele caber (nunca diminui). */
  #crescerLinhasParaTextoInclinado(): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervalo;
    const ctx = this.#canvas.getContext("2d");
    if (!aba || !p || !r || !ctx) return;
    let mudou = false;
    for (let l = r.l1; l <= Math.min(r.l2, r.l1 + 500); l++) {
      let precisa = 0;
      for (let c = r.c1; c <= Math.min(r.c2, r.c1 + 100); c++) {
        const cel = aba.celulas.get(chave(l, c));
        const est = cel && p.estilos[cel.estilo];
        if (!cel || !est?.rotacao || !cel.texto) continue;
        ctx.font = fonteCss(est);
        if (est.rotacao === 255) {
          // letras empilhadas: uma por linha
          precisa = Math.max(precisa, [...cel.texto.replace(/\n/g, "")].length * est.tamanho * PX * 1.2 + 6);
          continue;
        }
        const rad = (est.rotacao * Math.PI) / 180;
        const larg = ctx.measureText(cel.texto.replace(/\n/g, " ")).width;
        precisa = Math.max(precisa, Math.abs(larg * Math.sin(rad)) + est.tamanho * PX * 1.2 * Math.abs(Math.cos(rad)) + 6);
      }
      const alvo = Math.min(400, Math.ceil(precisa));
      if (alvo > (aba.alturasLinhas.get(l) ?? aba.alturaPadrao)) {
        aba.alturasLinhas.set(l, alvo);
        mudou = true;
      }
    }
    if (mudou) {
      this.#montarGeometria(aba);
      this.#agendar();
    }
  }

  /** Imprime a aba atual (ou a área de impressão). No diálogo do navegador dá para escolher "Salvar como PDF". */
  imprimir(): void {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!aba || !p) return;
    const html = htmlDeImpressao(aba, p.estilos, aba.impressao ?? {}, this.#criarEfeito(aba, p.estilos), this.#objetosParaImprimir(aba, p), { arquivo: this.#nomeDoArquivo, agora: new Date() });
    const quadro = document.createElement("iframe");
    quadro.setAttribute("aria-hidden", "true");
    quadro.title = "Impressão";
    Object.assign(quadro.style, { position: "fixed", right: "0", bottom: "0", width: "0", height: "0", border: "0", visibility: "hidden" });
    document.body.append(quadro);
    const doc = quadro.contentDocument;
    const janela = quadro.contentWindow;
    if (!doc || !janela) {
      quadro.remove();
      return;
    }
    doc.open();
    doc.write(html);
    doc.close();
    const remover = (): void => setTimeout(() => quadro.remove(), 500) as unknown as void;
    janela.addEventListener("afterprint", remover, { once: true });
    setTimeout(() => {
      try {
        janela.focus();
        janela.print();
      } finally {
        // navegadores sem "afterprint" (ou que imprimem sem bloquear): o quadro some depois de um tempo
        setTimeout(() => quadro.isConnected && quadro.remove(), 60_000);
      }
    }, 50);
  }

  /**
   * Muda a configuração de página da aba atual (desfaz com Ctrl+Z).
   * "area" usa a seleção atual; "limparArea" tira a área; "repetir" repete as linhas selecionadas em cada página.
   */
  configurarImpressao(acao: "paisagem" | "retrato" | "ajustar" | "area" | "limparArea" | "repetir" | "limparRepetir"): void {
    const aba = this.#aba;
    if (!aba || !this.#opcoes.editavel) return;
    const antes = aba.impressao ? { ...aba.impressao } : undefined;
    const novo = { ...(aba.impressao ?? {}) };
    const r = this.#intervalo;
    if (acao === "paisagem") novo.paisagem = true;
    else if (acao === "retrato") delete novo.paisagem;
    else if (acao === "ajustar") novo.ajustarLargura ? delete novo.ajustarLargura : (novo.ajustarLargura = true);
    else if (acao === "area") {
      if (!r) return;
      novo.area = { ...r };
    } else if (acao === "limparArea") delete novo.area;
    else if (acao === "repetir") {
      if (!r) return;
      novo.repetirLinhas = { l1: r.l1, l2: r.l2 };
    } else delete novo.repetirLinhas;
    const depois = Object.keys(novo).length ? novo : undefined;
    this.#cancelarEdicao();
    this.#executar({
      rotulo: "Configurar página",
      fazer() {
        aba.impressao = depois;
      },
      desfazer() {
        aba.impressao = antes;
      },
    });
  }

  /** Janela das margens (em centímetros) e do tamanho do papel. Entra no histórico como "Configurar página". */
  editarMargensEPapel(): Promise<void> {
    const aba = this.#aba;
    if (!aba || !this.#opcoes.editavel) return Promise.resolve();
    this.#confirmarEdicao();
    return new Promise((fim) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Margens e papel");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "380px", maxWidth: "94%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), boxShadow: "0 10px 30px rgba(0,0,0,.35)", font: "13px system-ui, sans-serif" });
      const estiloCampo = { padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", minWidth: "0" };
      const atual = aba.impressao ?? {};
      const m0 = atual.margens ?? MARGENS_PRONTAS.Normal;
      const emCm = (pol: number): string => (Math.round(pol * POLEGADA_EM_CM * 100) / 100).toString().replace(".", this.#regiao.decimal);
      const campos = {} as Record<"esq" | "dir" | "cima" | "baixo", { i: HTMLInputElement; original: number; mostrado: string }>;
      const grade = document.createElement("div");
      Object.assign(grade.style, { display: "grid", gridTemplateColumns: "1fr 1fr", gap: "8px" });
      for (const [k, rotulo] of [["cima", "Superior (cm)"], ["baixo", "Inferior (cm)"], ["esq", "Esquerda (cm)"], ["dir", "Direita (cm)"]] as const) {
        const l = document.createElement("label");
        Object.assign(l.style, { display: "flex", flexDirection: "column", gap: "3px" });
        const i = document.createElement("input");
        i.value = emCm(m0[k]);
        i.inputMode = "decimal";
        i.setAttribute("aria-label", rotulo);
        Object.assign(i.style, estiloCampo);
        l.append(rotulo, i);
        grade.append(l);
        campos[k] = { i, original: m0[k], mostrado: i.value };
      }
      const pronta = document.createElement("select");
      pronta.setAttribute("aria-label", "Margens prontas");
      pronta.append(new Option("Personalizadas", ""), ...(Object.keys(MARGENS_PRONTAS) as Array<keyof typeof MARGENS_PRONTAS>).map((n) => new Option(n, n)));
      const papel = document.createElement("select");
      papel.setAttribute("aria-label", "Tamanho do papel");
      for (const n of Object.keys(PAPEIS) as Papel[]) papel.append(new Option(n, n));
      papel.value = atual.papel ?? PAPEL_PADRAO;
      for (const s of [pronta, papel]) {
        Object.assign(s.style, estiloCampo);
        for (const o of Array.from(s.options)) Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
      }
      pronta.addEventListener("change", () => {
        const m = MARGENS_PRONTAS[pronta.value as keyof typeof MARGENS_PRONTAS];
        if (!m) return;
        for (const k of ["esq", "dir", "cima", "baixo"] as const) {
          campos[k].i.value = emCm(m[k]);
          campos[k].mostrado = campos[k].i.value;
          campos[k].original = m[k];
        }
      });
      const rotular = (t: string, el: HTMLElement): HTMLLabelElement => {
        const l = document.createElement("label");
        Object.assign(l.style, { display: "flex", flexDirection: "column", gap: "3px" });
        l.append(t, el);
        return l;
      };
      const aviso = document.createElement("div");
      aviso.setAttribute("role", "alert");
      aviso.style.color = "#d13438";
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (t: string, tipo: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = tipo;
        b.textContent = t;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      const titulo = document.createElement("strong");
      titulo.textContent = "Margens e papel";
      caixa.append(titulo, rotular("Tamanho do papel", papel), rotular("Margens prontas", pronta), grade, aviso, botoes);
      fundo.append(caixa);
      const aoTeclar = (e: KeyboardEvent): void => {
        if (e.key === "Escape") {
          e.stopPropagation();
          sair();
        }
      };
      document.addEventListener("keydown", aoTeclar, true);
      const sair = (): void => {
        document.removeEventListener("keydown", aoTeclar, true);
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        fim();
      };
      cancelar.addEventListener("click", sair);
      fundo.addEventListener("pointerdown", (e) => e.target === fundo && sair());
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const m = { esq: 0, dir: 0, cima: 0, baixo: 0 };
        for (const k of ["esq", "dir", "cima", "baixo"] as const) {
          const c = campos[k];
          if (c.i.value === c.mostrado) m[k] = c.original; // não mexeu: guarda o valor exato do arquivo
          else {
            const cm = Number(c.i.value.trim().replace(",", "."));
            if (!c.i.value.trim() || !Number.isFinite(cm) || cm < 0 || cm > 20) {
              aviso.textContent = "Use um número de 0 a 20 centímetros em cada margem.";
              c.i.focus();
              return;
            }
            m[k] = Math.round((cm / POLEGADA_EM_CM) * 1000) / 1000;
          }
        }
        const antes = aba.impressao ? { ...aba.impressao } : undefined;
        const novo = { ...(aba.impressao ?? {}) };
        const padrao = MARGENS_PRONTAS.Normal;
        if (m.esq === padrao.esq && m.dir === padrao.dir && m.cima === padrao.cima && m.baixo === padrao.baixo && !atual.margens) delete novo.margens;
        else novo.margens = m;
        if (papel.value === PAPEL_PADRAO) delete novo.papel;
        else novo.papel = papel.value as Papel;
        const depois = Object.keys(novo).length ? novo : undefined;
        sair();
        this.#cancelarEdicao();
        this.#executar({
          rotulo: "Configurar página",
          fazer() {
            aba.impressao = depois;
          },
          desfazer() {
            aba.impressao = antes;
          },
        });
      });
      this.#raiz.append(fundo);
      papel.focus();
    });
  }

  /** Janela para o cabeçalho e o rodapé da impressão (códigos do Excel: &P página, &N total, &D data, &A aba, &F arquivo). */
  editarCabecalhoRodape(): Promise<void> {
    const aba = this.#aba;
    if (!aba || !this.#opcoes.editavel) return Promise.resolve();
    this.#confirmarEdicao();
    return new Promise((fim) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Cabeçalho e rodapé");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "520px", maxWidth: "94%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), boxShadow: "0 10px 30px rgba(0,0,0,.35)", font: "13px system-ui, sans-serif" });
      const estiloCampo = { padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", minWidth: "0" };
      const atual = aba.impressao ?? {};
      const grupo = (titulo: string, cru: string | undefined): { el: HTMLElement; ler: () => string } => {
        const partes = dividirCabecalho(cru ?? "");
        const g = document.createElement("fieldset");
        Object.assign(g.style, { display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: "6px", border: `1px solid ${v("borda")}`, borderRadius: "8px", padding: "8px" });
        const lg = document.createElement("legend");
        lg.textContent = titulo;
        g.append(lg);
        const campos = (["esq", "cen", "dir"] as const).map((k) => {
          const i = document.createElement("input");
          i.value = partes[k];
          i.setAttribute("aria-label", `${titulo}, ${k === "esq" ? "esquerda" : k === "cen" ? "centro" : "direita"}`);
          i.placeholder = k === "esq" ? "Esquerda" : k === "cen" ? "Centro" : "Direita";
          Object.assign(i.style, estiloCampo);
          g.append(i);
          return [k, i] as const;
        });
        return { el: g, ler: () => juntarCabecalho(Object.fromEntries(campos.map(([k, i]) => [k, i.value])) as unknown as PartesDoTexto) };
      };
      const cab = grupo("Cabeçalho", atual.cabecalho);
      const rod = grupo("Rodapé", atual.rodape);
      const caixaMarcar = (texto: string, marcada: boolean): { el: HTMLLabelElement; i: HTMLInputElement } => {
        const l = document.createElement("label");
        Object.assign(l.style, { display: "flex", alignItems: "center", gap: "6px" });
        const i = document.createElement("input");
        i.type = "checkbox";
        i.checked = marcada;
        l.append(i, texto);
        return { el: l, i };
      };
      const umaPrimeira = caixaMarcar("Primeira página diferente", !!atual.primeiraDiferente);
      const primC = grupo("Cabeçalho da primeira página", atual.cabecalhoPrimeira);
      const primR = grupo("Rodapé da primeira página", atual.rodapePrimeira);
      const paresMarcar = caixaMarcar("Páginas pares diferentes", !!atual.paresDiferentes);
      const parC = grupo("Cabeçalho das páginas pares", atual.cabecalhoPar);
      const parR = grupo("Rodapé das páginas pares", atual.rodapePar);
      const mostrar = (): void => {
        for (const g of [primC, primR]) g.el.style.display = umaPrimeira.i.checked ? "grid" : "none";
        for (const g of [parC, parR]) g.el.style.display = paresMarcar.i.checked ? "grid" : "none";
      };
      umaPrimeira.i.addEventListener("change", mostrar);
      paresMarcar.i.addEventListener("change", mostrar);
      mostrar();
      const dica = document.createElement("div");
      dica.textContent = "Códigos: &P número da página · &N total de páginas · &D data · &T hora · &A nome da aba · &F nome do arquivo · && um & de verdade. Aparece ao imprimir ou salvar em PDF (Chrome e Edge).";
      Object.assign(dica.style, { opacity: "0.75", fontSize: "12px" });
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (t: string, tipo: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = tipo;
        b.textContent = t;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      const titulo = document.createElement("strong");
      titulo.textContent = "Cabeçalho e rodapé";
      Object.assign(caixa.style, { maxHeight: "90%", overflow: "auto" });
      caixa.append(titulo, cab.el, rod.el, umaPrimeira.el, primC.el, primR.el, paresMarcar.el, parC.el, parR.el, dica, botoes);
      fundo.append(caixa);
      const aoTeclar = (e: KeyboardEvent): void => {
        if (e.key === "Escape") {
          e.stopPropagation();
          sair();
        }
      };
      document.addEventListener("keydown", aoTeclar, true);
      const sair = (): void => {
        document.removeEventListener("keydown", aoTeclar, true);
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        fim();
      };
      cancelar.addEventListener("click", sair);
      fundo.addEventListener("pointerdown", (e) => e.target === fundo && sair());
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const antes = aba.impressao ? { ...aba.impressao } : undefined;
        const novo = { ...(aba.impressao ?? {}) };
        const c = cab.ler();
        const r = rod.ler();
        if (c) novo.cabecalho = c;
        else delete novo.cabecalho;
        if (r) novo.rodape = r;
        else delete novo.rodape;
        const marcar = (ligado: boolean, flag: "primeiraDiferente" | "paresDiferentes", a: "cabecalhoPrimeira" | "cabecalhoPar", b: "rodapePrimeira" | "rodapePar", ca: string, rb: string): void => {
          if (!ligado) {
            delete novo[flag];
            delete novo[a];
            delete novo[b];
            return;
          }
          novo[flag] = true;
          if (ca) novo[a] = ca;
          else delete novo[a];
          if (rb) novo[b] = rb;
          else delete novo[b];
        };
        marcar(umaPrimeira.i.checked, "primeiraDiferente", "cabecalhoPrimeira", "rodapePrimeira", primC.ler(), primR.ler());
        marcar(paresMarcar.i.checked, "paresDiferentes", "cabecalhoPar", "rodapePar", parC.ler(), parR.ler());
        const depois = Object.keys(novo).length ? novo : undefined;
        if (JSON.stringify(depois) !== JSON.stringify(antes)) {
          this.#executar({
            rotulo: "Cabeçalho e rodapé",
            fazer() {
              aba.impressao = depois;
            },
            desfazer() {
              aba.impressao = antes;
            },
          });
        }
        sair();
      });
      this.#raiz.append(fundo);
      (cab.el.querySelector("input") as HTMLInputElement).focus();
    });
  }

  #desenharRegiao(
    ctx: CanvasRenderingContext2D, aba: Aba, estilos: Estilo[], l1: number, l2: number, c1: number, c2: number,
    fx: (c: number) => number, fy: (l: number) => number, larguraVisivel: number, alturaVisivel: number,
  ): void {
    const { x, y } = this.#geo;
    const larg = (c: number): number => x[c + 1]! - x[c]!;
    const alt = (l: number): number => y[l + 1]! - y[l]!;

    const efeito = this.#criarEfeito(aba, estilos);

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
      const fundo = efeito(l, c)?.fundo ?? est?.fundo;
      if (fundo) {
        const r = retangulo(l, c);
        ctx.fillStyle = fundo;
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
        ctx.fillStyle = efeito(m.l1, m.c1)?.fundo ?? ((cel && estilos[cel.estilo]?.fundo) || this.#t.fundo);
        ctx.fillRect(r.x + 1, r.y + 1, r.w - 1, r.h - 1);
      }
    }

    // 3) barras de dados, ícones e texto
    for (const { l, c } of lista) {
      if (cobertas.has(chave(l, c))) continue;
      const ef = efeito(l, c);
      if (ef?.barra) {
        const r = retangulo(l, c);
        ctx.save();
        ctx.globalAlpha = 0.55;
        ctx.fillStyle = ef.barra.cor;
        ctx.fillRect(r.x + 2, r.y + 2, Math.max(2, (r.w - 4) * ef.barra.fracao), r.h - 4);
        ctx.restore();
      }
      const cel = aba.celulas.get(chave(l, c));
      if (!cel || cel.texto === "") continue;
      let est = estilos[cel.estilo];
      if (!est) continue;
      let r = retangulo(l, c);
      let mostrada = cel;
      if (ef) {
        if (ef.icone) {
          this.#icone(ctx, ef.icone, r.x + 9, r.y + r.h / 2);
          r = { ...r, x: r.x + 16, w: Math.max(0, r.w - 16) };
        }
        if (ef.esconderValor) continue;
        est = {
          ...est,
          negrito: ef.negrito ?? est.negrito,
          italico: ef.italico ?? est.italico,
          sublinhado: ef.sublinhado ?? est.sublinhado,
          tachado: ef.tachado ?? est.tachado,
          fundo: ef.fundo ?? est.fundo,
          cor: ef.cor ?? est.cor,
          corAutomatica: ef.cor ? false : est.corAutomatica,
        };
        if (ef.formato && !cel.erro) mostrada = { ...cel, texto: formatarValor(cel.valor, ef.formato, this.#regiao) };
      }
      this.#texto(ctx, aba, mostrada, est, r, l, c, !ancoras.has(chave(l, c)) && !ef?.icone, larg, larguraVisivel, fx, c2);
    }

    // 4) bordas
    for (const { l, c } of lista) {
      if (cobertas.has(chave(l, c))) continue;
      const cel = aba.celulas.get(chave(l, c));
      const est = cel ? estilos[cel.estilo] : undefined;
      const extras = efeito(l, c)?.bordas;
      if (!est && !extras) continue;
      const b = { ...est?.bordas, ...extras };
      if (!b.esq && !b.dir && !b.cima && !b.baixo) continue;
      const r = retangulo(l, c);
      if (b.esq) this.#borda(ctx, b.esq, r.x, r.y, r.x, r.y + r.h);
      if (b.dir) this.#borda(ctx, b.dir, r.x + r.w, r.y, r.x + r.w, r.y + r.h);
      if (b.cima) this.#borda(ctx, b.cima, r.x, r.y, r.x + r.w, r.y);
      if (b.baixo) this.#borda(ctx, b.baixo, r.x, r.y + r.h, r.x + r.w, r.y + r.h);
    }
    // 5) notas: triângulo vermelho no canto
    if (aba.comentarios?.size) {
      ctx.fillStyle = "#E81123";
      for (const { l, c } of lista) {
        if (cobertas.has(chave(l, c)) || !aba.comentarios.has(chave(l, c))) continue;
        const r = retangulo(l, c);
        ctx.beginPath();
        ctx.moveTo(r.x + r.w - 7, r.y + 1);
        ctx.lineTo(r.x + r.w - 1, r.y + 1);
        ctx.lineTo(r.x + r.w - 1, r.y + 7);
        ctx.closePath();
        ctx.fill();
      }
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

  /** Ícone de conjunto (setas ou bolinhas): o nível 0 é o pior. */
  #icone(ctx: CanvasRenderingContext2D, i: { conjunto: string; nivel: number; total: number }, x: number, y: number): void {
    const t = i.total > 1 ? i.nivel / (i.total - 1) : 1;
    ctx.save();
    ctx.fillStyle = /gray/i.test(i.conjunto) ? "#808080" : t < 0.34 ? "#E0453A" : t < 0.67 ? "#F2B200" : "#3CA64C";
    ctx.beginPath();
    if (/arrow|triangle/i.test(i.conjunto)) {
      ctx.translate(x, y);
      ctx.rotate((1 - t) * Math.PI); // baixo, lado, cima
      ctx.moveTo(0, -6);
      ctx.lineTo(6, 0);
      ctx.lineTo(2.5, 0);
      ctx.lineTo(2.5, 6);
      ctx.lineTo(-2.5, 6);
      ctx.lineTo(-2.5, 0);
      ctx.lineTo(-6, 0);
      ctx.closePath();
    } else ctx.arc(x, y, 5.5, 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();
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

    const rotacao = est.rotacao && est.rotacao !== 255 ? est.rotacao : 0;
    if (rotacao) {
      // texto inclinado: uma linha, centrada (ou encostada de lado) na célula, e cortada nas bordas dela
      ctx.save();
      ctx.beginPath();
      ctx.rect(r.x, r.y, r.w, r.h);
      ctx.clip();
      const rad = (rotacao * Math.PI) / 180;
      const ocupaW = Math.abs(largTexto * Math.cos(rad)) + Math.abs(tam * 1.2 * Math.sin(rad));
      const ocupaH = Math.abs(largTexto * Math.sin(rad)) + Math.abs(tam * 1.2 * Math.cos(rad));
      const cx = h === "left" ? r.x + pad + ocupaW / 2 : h === "right" ? r.x + r.w - pad - ocupaW / 2 : r.x + r.w / 2;
      const cy = est.alinhamentoV === "top" ? r.y + ocupaH / 2 : est.alinhamentoV === "center" ? r.y + r.h / 2 : r.y + r.h - ocupaH / 2;
      ctx.translate(cx, cy);
      ctx.rotate(-rad);
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.fillText(texto.replace(/\n/g, " "), 0, 0);
      if (est.sublinhado) ctx.fillRect(-largTexto / 2, tam * 0.55, largTexto, 1);
      if (est.tachado) ctx.fillRect(-largTexto / 2, 0, largTexto, 1);
      ctx.restore();
      return;
    }
    // recuo: 3 espaços por nível, só para texto à esquerda ou à direita
    const recuoPx = est.recuo && (h === "left" || h === "right") ? est.recuo * 3 * ctx.measureText(" ").width : 0;

    ctx.save();
    ctx.beginPath();
    ctx.rect(areaX, r.y, areaW, r.h);
    ctx.clip();

    const linhas: string[] = est.rotacao === 255 ? [...texto.replace(/\n/g, "")] : est.quebra ? quebrarTexto((t) => ctx.measureText(t).width, texto, r.w - 2 * pad) : [texto.replace(/\n/g, " ")];

    const alturaLinha = tam * 1.2;
    const blocoH = alturaLinha * linhas.length;
    let yy = est.alinhamentoV === "top" ? r.y + alturaLinha - 3 : est.alinhamentoV === "center" ? r.y + (r.h - blocoH) / 2 + alturaLinha - 3 : r.y + r.h - blocoH + alturaLinha - 3;
    for (const linha of linhas) {
      largTexto = ctx.measureText(linha).width;
      let xx = areaX + pad + recuoPx;
      if (h === "center" || est.rotacao === 255) xx = r.x + (r.w - largTexto) / 2;
      else if (h === "right") xx = r.x + r.w - pad - recuoPx - largTexto;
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
      this.#marcaDeGrupo(ctx, aba, "colunas", c, cx, 0, cw, this.#ac);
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
      this.#marcaDeGrupo(ctx, aba, "linhas", l, 0, ly, this.#lc, lh);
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

  // ---- grupos (estrutura de tópicos)

  /** Barra no canto do cabeçalho de quem está num grupo, e o quadradinho de + ou − no resumo do grupo. */
  #marcaDeGrupo(ctx: CanvasRenderingContext2D, aba: Aba, eixo: "linhas" | "colunas", k: number, x0: number, y0: number, larg: number, alt: number): void {
    if (!aba.nivelLinhas && !aba.nivelColunas) return;
    const linhas = eixo === "linhas";
    const nivel = nivelDe(aba, eixo, k);
    if (nivel > 0) {
      ctx.fillStyle = this.#t.selecao;
      if (linhas) ctx.fillRect(x0, y0, 2 + Math.min(nivel, 4), alt);
      else ctx.fillRect(x0, y0, larg, 2 + Math.min(nivel, 4));
    }
    if (nivelDe(aba, eixo, k - 1) <= nivel) return;
    const grupo = grupoDoResumo(aba, eixo, k);
    if (!grupo) return;
    const bx = x0 + 3;
    const by = linhas ? y0 + (alt - SINAL) / 2 : y0 + (alt - SINAL) / 2;
    ctx.save();
    ctx.lineWidth = 1;
    ctx.strokeStyle = this.#t.cabTexto;
    ctx.fillStyle = this.#t.fundo;
    ctx.fillRect(bx, by, SINAL, SINAL);
    ctx.strokeRect(bx + 0.5, by + 0.5, SINAL - 1, SINAL - 1);
    ctx.beginPath();
    ctx.moveTo(bx + 2.5, by + SINAL / 2);
    ctx.lineTo(bx + SINAL - 2.5, by + SINAL / 2);
    if (recolhido(aba, eixo, grupo)) {
      ctx.moveTo(bx + SINAL / 2, by + 2.5);
      ctx.lineTo(bx + SINAL / 2, by + SINAL - 2.5);
    }
    ctx.stroke();
    ctx.restore();
  }

  /** Clique no quadradinho do resumo: recolhe ou expande o grupo. Devolve true se o clique foi dele. */
  #apertarSinalDeGrupo(e: PointerEvent, aba: Aba): boolean {
    if (!this.#opcoes.editavel || (!aba.nivelLinhas && !aba.nivelColunas)) return false;
    const alvo = this.#alvo(e);
    if (!alvo || (alvo.zona !== "linha" && alvo.zona !== "coluna")) return false;
    const r = this.#rolagem.getBoundingClientRect();
    const px = (e.clientX - r.left) / this.#zoom;
    const py = (e.clientY - r.top) / this.#zoom;
    const { x, y } = this.#geo;
    let cmd: Comando | null = null;
    if (alvo.zona === "linha") {
      const fr = aba.congelarLinhas;
      const topo = this.#ac + y[alvo.l]! - (alvo.l < fr ? 0 : this.#rolagem.scrollTop / this.#zoom);
      if (px >= 2 && px <= 3 + SINAL + 2 && py >= topo + (y[alvo.l + 1]! - y[alvo.l]! - SINAL) / 2 - 2 && py <= topo + (y[alvo.l + 1]! - y[alvo.l]! + SINAL) / 2 + 2) cmd = comandoAlternarGrupo(aba, "linhas", alvo.l);
    } else {
      const fc = aba.congelarColunas;
      const esq = this.#lc + x[alvo.c]! - (alvo.c < fc ? 0 : this.#rolagem.scrollLeft / this.#zoom);
      if (px - esq >= 2 && px - esq <= 3 + SINAL + 2 && py >= (this.#ac - SINAL) / 2 - 2 && py <= (this.#ac + SINAL) / 2 + 2) cmd = comandoAlternarGrupo(aba, "colunas", alvo.c);
    }
    if (!cmd) return false;
    e.preventDefault();
    this.#confirmarEdicao();
    this.#executar(cmd);
    return true;
  }

  /** Agrupa as linhas ou colunas da seleção (cada chamada sobe um nível). */
  agrupar(eixo: "linhas" | "colunas"): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!this.#opcoes.editavel || !aba || !r) return;
    this.#cancelarEdicao();
    this.#executar(comandoAgrupar(aba, eixo, eixo === "linhas" ? r.l1 : r.c1, eixo === "linhas" ? r.l2 : r.c2));
  }

  /** Tira um nível de agrupamento das linhas ou colunas da seleção. */
  desagrupar(eixo: "linhas" | "colunas"): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!this.#opcoes.editavel || !aba || !r) return;
    this.#cancelarEdicao();
    this.#executar(comandoDesagrupar(aba, eixo, eixo === "linhas" ? r.l1 : r.c1, eixo === "linhas" ? r.l2 : r.c2));
  }

  /** Mostra só até o nível `n` dos grupos (1 = tudo recolhido). */
  mostrarNivelDeGrupo(eixo: "linhas" | "colunas", n: number): void {
    const aba = this.#aba;
    if (!this.#opcoes.editavel || !aba) return;
    this.#cancelarEdicao();
    this.#executar(comandoMostrarNivel(aba, eixo, n));
  }

  // ---- gráficos

  /** Retângulo do gráfico na tela (px sem zoom) e a área onde ele pode aparecer (o painel da célula âncora). */
  #retGrafico(aba: Aba, g: Flutuante): { x: number; y: number; w: number; h: number; clip: [number, number, number, number] } {
    const { x, y } = this.#geo;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const sx = this.#rolagem.scrollLeft / this.#zoom;
    const sy = this.#rolagem.scrollTop / this.#zoom;
    const p = posicaoAbsoluta(aba, g);
    const presoX = g.c < fc;
    const presoY = g.l < fr;
    return {
      x: this.#lc + p.x - (presoX ? 0 : sx),
      y: this.#ac + p.y - (presoY ? 0 : sy),
      w: g.largura,
      h: g.altura,
      clip: [
        presoX ? this.#lc : this.#lc + x[fc]!,
        presoY ? this.#ac : this.#ac + y[fr]!,
        presoX ? this.#lc + x[fc]! : this.#cw,
        presoY ? this.#ac + y[fr]! : this.#ch,
      ],
    };
  }

  #desenharGraficos(ctx: CanvasRenderingContext2D, aba: Aba, planilha: Planilha): void {
    const lista = objetosDe(aba);
    if (!lista.length) return;
    const cores = { fundo: this.#t.fundo, texto: this.#t.textoAuto, grade: this.#t.grade, borda: this.#t.separador };
    const fmt = (n: number): string => String(Math.round(n * 100) / 100).replace(".", this.#regiao.decimal);
    for (const g of lista) {
      const r = this.#retGrafico(aba, g);
      if (r.x > this.#cw || r.y > this.#ch || r.x + r.w < 0 || r.y + r.h < 0) continue;
      ctx.save();
      ctx.beginPath();
      ctx.rect(r.clip[0], r.clip[1], Math.max(0, r.clip[2] - r.clip[0]), Math.max(0, r.clip[3] - r.clip[1]));
      ctx.clip();
      if (g.tipo === "imagem") this.#desenharImagem(ctx, g, r);
      else desenharGrafico(ctx, g, dadosDoGrafico(planilha, this.#abaAtual, g), r, cores, fmt);
      if (g === this.#graficoSel && this.#opcoes.editavel) {
        ctx.strokeStyle = this.#t.selecao;
        ctx.lineWidth = 2;
        ctx.strokeRect(r.x, r.y, r.w, r.h);
        for (const [, hx, hy] of alcas(r)) {
          ctx.fillStyle = this.#t.fundo;
          ctx.fillRect(hx - 4, hy - 4, 8, 8);
          ctx.lineWidth = 1.5;
          ctx.strokeRect(hx - 4, hy - 4, 8, 8);
        }
      }
      ctx.restore();
    }
  }

  #desenharImagem(ctx: CanvasRenderingContext2D, img: Imagem, r: { x: number; y: number; w: number; h: number }): void {
    const pronta = this.#imagens.get(img.dados);
    if (pronta) {
      ctx.drawImage(pronta, r.x, r.y, r.w, r.h);
      return;
    }
    if (pronta === undefined) {
      this.#imagens.set(img.dados, null);
      createImageBitmap(new Blob([img.dados as Uint8Array<ArrayBuffer>], { type: img.mime })).then(
        (b) => {
          this.#imagens.set(img.dados, b);
          this.#agendar();
        },
        () => {}, // formato que o navegador não desenha (EMF, WMF...): fica o quadro, e o arquivo é preservado
      );
    }
    ctx.strokeStyle = this.#t.separador;
    ctx.strokeRect(r.x + 0.5, r.y + 0.5, r.w - 1, r.h - 1);
    ctx.fillStyle = this.#t.textoAuto;
    ctx.font = "12px system-ui, sans-serif";
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    ctx.fillText("Imagem", r.x + r.w / 2, r.y + r.h / 2);
  }

  /** O que está sob o ponteiro entre os gráficos: uma alça do gráfico selecionado ou o corpo de algum. */
  #sobGrafico(e: PointerEvent, aba: Aba): { g: Flutuante; modo: ModoGrafico } | null {
    const lista = objetosDe(aba);
    if (!lista.length) return null;
    const rb = this.#rolagem.getBoundingClientRect();
    const px = (e.clientX - rb.left) / this.#zoom;
    const py = (e.clientY - rb.top) / this.#zoom;
    const sel = this.#graficoSel;
    if (sel && lista.includes(sel)) {
      const r = this.#retGrafico(aba, sel);
      for (const [modo, hx, hy] of alcas(r)) if (Math.abs(px - hx) <= 6 && Math.abs(py - hy) <= 6) return { g: sel, modo };
    }
    for (let i = lista.length - 1; i >= 0; i--) {
      const g = lista[i]!;
      const r = this.#retGrafico(aba, g);
      const dentroDoPainel = px >= r.clip[0] && px <= r.clip[2] && py >= r.clip[1] && py <= r.clip[3];
      if (dentroDoPainel && px >= r.x && px <= r.x + r.w && py >= r.y && py <= r.y + r.h) return { g, modo: "mover" };
    }
    return null;
  }

  #apertarGrafico(e: PointerEvent, aba: Aba): boolean {
    if (!this.#opcoes.editavel) return false;
    const alvo = this.#sobGrafico(e, aba);
    if (!alvo) return false;
    this.#confirmarEdicao();
    this.#rolagem.focus({ preventScroll: true });
    this.#graficoSel = alvo.g;
    const p = posicaoAbsoluta(aba, alvo.g);
    this.#arrasteGrafico = {
      g: alvo.g,
      modo: alvo.modo,
      cx: e.clientX,
      cy: e.clientY,
      orig: { x: p.x, y: p.y, w: alvo.g.largura, h: alvo.g.altura },
      antes: { l: alvo.g.l, c: alvo.g.c, dx: alvo.g.dx, dy: alvo.g.dy, largura: alvo.g.largura, altura: alvo.g.altura },
    };
    this.#rolagem.setPointerCapture(e.pointerId);
    e.preventDefault();
    this.#agendar();
    return true;
  }

  #moverGrafico(e: PointerEvent, aba: Aba): void {
    const a = this.#arrasteGrafico!;
    const dx = (e.clientX - a.cx) / this.#zoom;
    const dy = (e.clientY - a.cy) / this.#zoom;
    let { x, y, w, h } = a.orig;
    const m = a.modo;
    if (m === "mover") {
      x += dx;
      y += dy;
    } else {
      if (m.includes("w")) {
        const nx = Math.min(x + dx, x + w - MIN_GRAF_W);
        w += x - nx;
        x = nx;
      }
      if (m.includes("e")) w = Math.max(MIN_GRAF_W, w + dx);
      if (m.includes("n")) {
        const ny = Math.min(y + dy, y + h - MIN_GRAF_H);
        h += y - ny;
        y = ny;
      }
      if (m.includes("s")) h = Math.max(MIN_GRAF_H, h + dy);
    }
    if (a.g.tipo === "imagem" && m.length === 2 && m !== "mover") {
      const h2 = (w * a.orig.h) / a.orig.w;
      if (m.includes("n")) y += h - h2;
      h = h2;
    }
    const ancora = ancoraDePosicao(aba, Math.max(0, x), Math.max(0, y));
    Object.assign(a.g, ancora, { largura: w, altura: h });
    this.#montarGeometria(aba);
    this.#agendar();
  }

  #soltarGrafico(e: PointerEvent): void {
    const a = this.#arrasteGrafico!;
    this.#arrasteGrafico = null;
    if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
    const depois = { l: a.g.l, c: a.g.c, dx: a.g.dx, dy: a.g.dy, largura: a.g.largura, altura: a.g.altura };
    if (JSON.stringify(depois) === JSON.stringify(a.antes)) return;
    const g = a.g;
    this.#executar({
      rotulo: a.modo === "mover" ? "Mover gráfico" : "Redimensionar gráfico",
      fazer: () => Object.assign(g, depois),
      desfazer: () => Object.assign(g, a.antes),
    });
  }

  #apagarGrafico(): void {
    const aba = this.#aba;
    const g = this.#graficoSel;
    if (!aba || !g) return;
    const lista: Flutuante[] | undefined = g.tipo === "imagem" ? aba.imagens : aba.graficos;
    const i = lista?.indexOf(g) ?? -1;
    if (!lista || i < 0) return;
    this.#graficoSel = null;
    this.#executar({
      rotulo: g.tipo === "imagem" ? "Excluir imagem" : "Excluir gráfico",
      fazer: () => {
        const k = lista.indexOf(g);
        if (k >= 0) lista.splice(k, 1);
      },
      desfazer: () => {
        lista.splice(Math.min(i, lista.length), 0, g);
      },
    });
  }

  /** Coloca uma imagem na célula ativa, no tamanho natural (limitado a 480 px de largura). */
  async inserirImagem(dados: Uint8Array, mime: string, nome?: string): Promise<Imagem | null> {
    const aba = this.#aba;
    if (!aba || !this.#opcoes.editavel) return null;
    let bitmap: ImageBitmap;
    try {
      bitmap = await createImageBitmap(new Blob([dados as Uint8Array<ArrayBuffer>], { type: mime }));
    } catch {
      return null;
    }
    if (this.#aba !== aba) return null;
    const escala = Math.min(1, 480 / bitmap.width, 360 / bitmap.height);
    const img: Imagem = { tipo: "imagem", mime, dados, nome, l: this.#sel?.l ?? 0, c: this.#sel?.c ?? 0, dx: 0, dy: 0, largura: Math.round(bitmap.width * escala), altura: Math.round(bitmap.height * escala) };
    this.#imagens.set(dados, bitmap);
    const lista = (aba.imagens ??= []);
    this.#executar({
      rotulo: "Inserir imagem",
      fazer: () => {
        if (!lista.includes(img)) lista.push(img);
      },
      desfazer: () => {
        const k = lista.indexOf(img);
        if (k >= 0) lista.splice(k, 1);
      },
    });
    this.#graficoSel = img;
    this.#agendar();
    return img;
  }

  #escolherImagem(): void {
    const entrada = document.createElement("input");
    entrada.type = "file";
    entrada.accept = "image/png,image/jpeg,image/gif,image/bmp";
    entrada.addEventListener("change", () => {
      const f = entrada.files?.[0];
      if (f) void f.arrayBuffer().then((b) => this.inserirImagem(new Uint8Array(b), f.type || "image/png", f.name));
    });
    entrada.click();
  }

  // ---- formatação condicional

  #trocarRegras(rotulo: string, novas: RegraCondicional[]): void {
    const aba = this.#aba;
    if (!aba || !this.#opcoes.editavel) return;
    const antes = aba.condicionais ?? [];
    this.#executar({
      rotulo,
      fazer: () => {
        aba.condicionais = novas;
      },
      desfazer: () => {
        aba.condicionais = antes;
      },
    });
  }

  /** Cria uma regra pronta na seleção. Sem `respostas`, pergunta os valores à pessoa. */
  async formatarCondicional(tipo: TipoRapido, respostas?: string[]): Promise<void> {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!aba || !r || !this.#opcoes.editavel) return;
    const dadas = respostas ?? [];
    if (!respostas) {
      for (const pergunta of PERGUNTAS[tipo]) {
        const x = await this.#perguntar(pergunta);
        if (x === null || x.trim() === "") return;
        dadas.push(x);
      }
      // a pessoa pode ter trocado de aba enquanto a caixa estava aberta
      if (this.#aba !== aba) return;
    }
    // coluna ou linha inteira: guarda só até onde há dados, para não pesar
    const intervalo = { l1: r.l1, c1: r.c1, l2: r.l2 >= LIM_LINHAS - 1 ? Math.max(r.l1, aba.linhas - 1) : r.l2, c2: r.c2 >= LIM_COLUNAS - 1 ? Math.max(r.c1, aba.colunas - 1) : r.c2 };
    const atuais = aba.condicionais ?? [];
    // a regra nova passa na frente das que já existem
    const regra = regraRapida(tipo, intervalo, dadas, 1, this.#regiao.decimal);
    this.#trocarRegras("Formatação condicional", [regra, ...atuais.map((x) => ({ ...x, prioridade: x.prioridade + 1 }))]);
  }

  /** Baixa as gratuitas que faltam e redesenha quando chegarem. */
  #carregarFontes(nomes: string[]): void {
    if (this.#opcoes.fontesDaWeb === false) return;
    for (const nome of new Set(nomes)) {
      void carregarFonte(nome).then((ok) => {
        if (ok) this.#agendar();
      });
    }
  }

  /** Lê as fontes instaladas no computador de quem está usando (o navegador pede a permissão). */
  async usarFontesDoComputador(): Promise<boolean> {
    const nomes = await fontesDoComputador();
    this.#fontesNegadas = !nomes;
    if (nomes) this.#fontesLocais = nomes;
    this.#atualizarBarra();
    this.#agendar();
    return !!nomes;
  }

  /** Caixa própria para pedir um valor (o `prompt` do navegador trava a página e não segue o tema). null = cancelou. */
  #perguntar(pergunta: string, inicial = "", varias = false): Promise<string | null> {
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", pergunta);
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "320px", maxWidth: "90%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const rotulo = document.createElement("label");
      rotulo.textContent = pergunta;
      const campo = document.createElement(varias ? "textarea" : "input");
      if (varias) Object.assign((campo as HTMLTextAreaElement).style, { minHeight: "90px", resize: "vertical" });
      // na nota, Ctrl+Enter confirma (Enter quebra a linha)
      if (varias) campo.addEventListener("keydown", (e) => (e as KeyboardEvent).key === "Enter" && ((e as KeyboardEvent).ctrlKey || (e as KeyboardEvent).metaKey) && caixa.requestSubmit());
      campo.dataset.pergunta = "1";
      campo.value = inicial;
      Object.assign(campo.style, { padding: "6px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit" });
      rotulo.append(campo);
      Object.assign(rotulo.style, { display: "flex", flexDirection: "column", gap: "8px" });
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (texto: string, tipo: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = tipo;
        b.textContent = texto;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      caixa.append(rotulo, botoes);
      fundo.append(caixa);
      const fechar = (valor: string | null): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(valor);
      };
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        fechar(campo.value);
      });
      cancelar.addEventListener("click", () => fechar(null));
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(null);
      });
      this.#raiz.append(fundo);
      campo.focus();
      campo.select();
    });
  }

  limparCondicionais(escopo: "selecao" | "planilha"): void {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!aba?.condicionais?.length) return;
    const cruza = (i: Intervalo): boolean => !!r && i.l1 <= r.l2 && i.l2 >= r.l1 && i.c1 <= r.c2 && i.c2 >= r.c1;
    this.#trocarRegras("Limpar regras", escopo === "planilha" ? [] : aba.condicionais.filter((x) => !x.intervalos.some(cruza)));
  }

  get objetoSelecionado(): Flutuante | null {
    return this.#graficoSel;
  }

  /** Cria um gráfico com os dados selecionados (ou o bloco de dados em volta da célula ativa) e o seleciona. */
  inserirGrafico(tipo: TipoGrafico): Grafico | null {
    const aba = this.#aba;
    if (!aba || !this.#opcoes.editavel) return null;
    let r = this.#intervalo;
    if (!r) return null;
    if (r.l1 === r.l2 && r.c1 === r.c2) r = regiaoAtual(aba, { l: r.l1, c: r.c1 });
    const g = graficoDaSelecao(aba, r, tipo);
    if (!g) return null;
    const lista = (aba.graficos ??= []);
    this.#executar({
      rotulo: "Inserir gráfico",
      fazer: () => {
        if (!lista.includes(g)) lista.push(g);
      },
      desfazer: () => {
        const k = lista.indexOf(g);
        if (k >= 0) lista.splice(k, 1);
      },
    });
    this.#graficoSel = g;
    this.#agendar();
    return g;
  }

  get graficoSelecionado(): Grafico | null {
    return this.#graficoSel && this.#graficoSel.tipo !== "imagem" ? this.#graficoSel : null;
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
    const destino = this.#alca?.destino?.area;
    if (destino) {
      ctx.setLineDash([4, 3]);
      ctx.lineWidth = 1.5;
      const ate = (v: number, max: number): number => Math.min(v, max - 1);
      ctx.strokeRect(fx(destino.c1) + 0.5, fy(destino.l1) + 0.5, x[ate(destino.c2, nc) + 1]! - x[destino.c1]!, y[ate(destino.l2, nl) + 1]! - y[destino.l1]!);
      ctx.setLineDash([]);
    }
    const alca = this.#posicaoDaAlca();
    if (alca && !this.#graficoSel) {
      ctx.fillStyle = this.#t.fundo;
      ctx.fillRect(alca.x - 4, alca.y - 4, 8, 8);
      ctx.fillStyle = this.#t.selecao;
      ctx.fillRect(alca.x - 3, alca.y - 3, 6, 6);
    }
    ctx.restore();
    this.#posicionarEditor();
  }
}
