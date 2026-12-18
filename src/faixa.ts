import { ESTILOS_PRONTOS } from "./estilosPadrao";
import { ESTILOS_DE_TABELA } from "./tabela";
import { v } from "./tema";
import { FONTES_GRATUITAS } from "./fontes";
import type { TipoGrafico } from "./model";
import type { TipoRapido } from "./regrasRapidas";

/** Faixa de opções no estilo do Excel moderno: abas de texto, cartão arredondado, ícones compactos, menus. Só monta DOM e chama as ações. */

export type CampoBooleano = "negrito" | "italico" | "sublinhado" | "tachado";

export interface AcoesEdicao {
  /** Configuração de página: orientação, ajuste, área de impressão e linhas repetidas. */
  pagina(acao: AcaoPagina): void;
  desfazer(): void;
  refazer(): void;
  salvar(): void;
  colar(): void;
  recortar(): void;
  pincel(): void;
  alternar(campo: CampoBooleano): void;
  fonte(nome: string): void;
  fontesDoComputador(): void;
  tamanho(n: number): void;
  tamanhoPasso(delta: 1 | -1): void;
  corFonte(cor: string): void;
  corFundo(cor: string | null): void;
  alinharH(h: "left" | "center" | "right"): void;
  alinharV(a: "top" | "center" | "bottom"): void;
  /** Aumenta (+1) ou diminui (-1) o recuo do texto. */
  recuo(delta: 1 | -1): void;
  /** Orientação do texto em graus (-90 a 90; 0 = horizontal; 255 = letras empilhadas). */
  orientar(graus: number): void;
  quebra(): void;
  formato(codigo: string): void;
  /** Aplica um estilo de célula pronto ("Bom", "Ruim", "Título 1"…) à seleção. */
  estiloPronto(nome: string): void;
  casas(delta: 1 | -1): void;
  mesclar(): void;
  bordas(tipo: "todas" | "contorno" | "nenhuma"): void;
  estrutura(acao: "inserirLinha" | "excluirLinha" | "inserirColuna" | "excluirColuna"): void;
  limpar(modo: "tudo" | "conteudo" | "formatos"): void;
  ordenar(crescente: boolean): void;
  ordenarPersonalizado(): void;
  preencher(sentido: "baixo" | "direita"): void;
  autoSoma(): void;
  filtro(): void;
  validacao(): void;
  limparValidacao(): void;
  nomes(): void;
  /** Agrupar, desagrupar e mostrar níveis (estrutura de tópicos). */
  grupo(acao: "agruparLinhas" | "agruparColunas" | "desagruparLinhas" | "desagruparColunas" | { nivel: "linhas" | "colunas"; n: number }): void;
  /** Maior nível de agrupamento em uso nas linhas e nas colunas. */
  niveisDeGrupo(): { linhas: number; colunas: number };
  localizar(substituir: boolean): void;
  grafico(tipo: TipoGrafico): void;
  imagem(): void;
  condicional(tipo: TipoRapido): void;
  tabela(acao: AcaoTabela): void;
  comentario(): void;
  link(): void;
  /** Como está a tabela da célula ativa (null = a célula não está numa tabela). */
  estadoTabela(): EstadoTabela | null;
  limparCondicional(escopo: "selecao" | "planilha"): void;
  ocultar(eixo: "linhas" | "colunas", ocultar: boolean): void;
  /** Depois de usar um controle da faixa, o teclado volta para a grade. */
  devolverFoco(): void;
}

export interface EstadoEdicao {
  podeDesfazer: boolean;
  podeRefazer: boolean;
  negrito: boolean;
  italico: boolean;
  sublinhado: boolean;
  tachado: boolean;
  fonte: string;
  fontesLocais: string[];
  acessoAsFontes: "pedir" | "liberado" | "negado" | "indisponivel";
  tamanho: number;
  alinhamentoH: string;
  alinhamentoV: string;
  quebra: boolean;
  formato: string;
  mesclada: boolean;
  corFonte: string;
  corFundo: string;
  pincelAtivo: boolean;
}

export const FORMATOS_DA_FAIXA: Array<[string, string]> = [
  ["Geral", "General"],
  ["Número", "0.00"],
  ["Milhar", "#,##0.00"],
  ["Moeda (R$)", '"R$" #,##0.00'],
  ["Porcentagem", "0%"],
  ["Porcentagem 0,00%", "0.00%"],
  ["Data", "dd/mm/yyyy"],
  ["Hora", "hh:mm"],
];

export const FONTES_DA_FAIXA = ["Calibri", "Arial", "Times New Roman", "Courier New", "Verdana", "Georgia", "Tahoma", "Segoe UI", "Roboto", "Cambria", "Trebuchet MS", "Comic Sans MS"];
export const TAMANHOS_DA_FAIXA = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
export const CORES_DA_FAIXA = [
  "#000000", "#7F7F7F", "#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#0070C0", "#002060", "#7030A0",
  "#FFFFFF", "#D9D9D9", "#F8CBAD", "#FFE699", "#FFF2CC", "#E2EFDA", "#C6E0B4", "#BDD7EE", "#DDEBF7", "#D9E1F2", "#E4DFEC", "#FCE4D6",
];

export interface AcoesFaixa {
  edicao?: AcoesEdicao;
  copiar(): void;
  ajustarColunas(): void;
  ajustarLinhas(): void;
  zoomMais(): void;
  zoomMenos(): void;
  zoom100(): void;
  alternarGrade(): void;
  alternarCabecalhos(): void;
  alternarBarraDeFormula(): void;
  alternarCongelar(): void;
  alternarTema(): void;
  /** Imprime ou salva em PDF (funciona também só para leitura). */
  imprimir(): void;
}

export type AcaoPagina = "paisagem" | "retrato" | "ajustar" | "area" | "limparArea" | "repetir" | "limparRepetir" | "cabecalho" | "margens";

export interface EstadoFaixa {
  zoom: number;
  grade: boolean;
  cabecalhos: boolean;
  barraDeFormula: boolean;
  congelado: boolean;
  temSelecao: boolean;
  escuro: boolean;
  edicao?: EstadoEdicao | undefined;
}

export interface Faixa {
  el: HTMLElement;
  atualizar(estado: EstadoFaixa): void;
}

/** Ícones (traços de 24x24, estilo contorno). */
const ICONES: Record<string, string> = {
  funil: "M4 5h16l-6 7v6l-4 2v-8z",
  link: "M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1",
  nota: "M4 4h16v12H9l-5 4z M8 9h8 M8 12h5",
  orientacaoTexto: "M5 19l7-7 M12 12l2-5 5 5-5 2z M4 20h6",
  imprimir: "M7 9V3h10v6 M7 17H4V9h16v8h-3 M7 13h10v8H7z",
  orientacao: "M6 3h9l3 3v15H6z M14 3v4h4",
  area: "M4 4h16v16H4z M4 9h16 M9 4v16",
  tabela: "M3 4h18v16H3zM3 9h18M3 14h18M9 9v11M15 9v11",
  validar: "M4 4h12v4H4zM4 10h7v4H4zM4 16h7v4H4zM13 16l3 3 5-6",
  nomes: "M4 6h16v12H4z M4 10h16 M9 10v8 M13 13h5 M13 16h3",
  lupa: "M10.5 4a6.5 6.5 0 110 13 6.5 6.5 0 010-13z M15.5 15.5L20 20",
  imagem: "M4 5h16v14H4z M4 16l5-5 4 4 3-3 4 4 M15.5 9h.01",
  condicional: "M4 4h16v16H4z M4 9h16 M4 14h16 M10 4v16 M13 11h5 M13 16.5h3",
  gColuna: "M4 20h16 M6 20v-8h3v8 M11 20V6h3v14 M16 20v-5h3v5",
  gBarra: "M4 4v16 M4 6h9v3H4z M4 11h14v3H4z M4 16h6v3H4z",
  gLinha: "M3 19l5-7 4 3 8-10 M3 4v16h18",
  gArea: "M3 20V12l5-4 4 3 8-6v15z",
  gPizza: "M12 3v9h9 M20.5 14A9 9 0 119 3.5",
  gDispersao: "M3 3v18h18 M8 15h.01 M12 10h.01 M16 13h.01 M18 7h.01 M7 8h.01",
  salvar: "M5 3h11l3 3v15H5z M8 3v6h8V3 M8 21v-7h8v7",
  desfazer: "M9 14L4 9l5-5 M4 9h10a6 6 0 010 12h-3",
  refazer: "M15 14l5-5-5-5 M20 9H10a6 6 0 000 12h3",
  copiar: "M8 8h11v13H8z M5 16V3h11",
  recortar: "M6 3l12 14 M18 3L6 17 M5 17a2.5 2.5 0 105 0 2.5 2.5 0 10-5 0 M14 17a2.5 2.5 0 105 0 2.5 2.5 0 10-5 0",
  colar: "M9 4h6v3H9z M7 5H5v16h14V5h-2 M9 12h6 M9 16h6",
  pincel: "M14 4l6 6-8 8H6v-6z M4 20h6",
  esq: "M4 6h16 M4 10h10 M4 14h16 M4 18h10",
  cen: "M4 6h16 M7 10h10 M4 14h16 M7 18h10",
  dir: "M4 6h16 M10 10h10 M4 14h16 M10 18h10",
  topo: "M4 4h16 M8 9h8v6H8z",
  meio: "M4 12h4 M16 12h4 M8 8h8v8H8z",
  baixo: "M4 20h16 M8 9h8v6H8z",
  quebra: "M4 6h16 M4 12h12a3 3 0 010 6h-4 M14 15l-2 3 2 3",
  mesclar: "M3 5h18v14H3z M12 5v4 M12 15v4 M8 12h8 M10 10l-2 2 2 2 M14 10l2 2-2 2",
  maisLinha: "M3 5h18v7H3z M12 15v6 M9 18h6",
  menosLinha: "M3 5h18v7H3z M9 18h6",
  maisColuna: "M4 3h8v18H4z M15 12h6 M18 9v6",
  menosColuna: "M4 3h8v18H4z M15 12h6",
  limpar: "M7 21h13 M5 15l9-9 5 5-6 6H8z",
  az: "M4 6h7 M4 12h5 M4 18h3 M16 5v14 M13 16l3 3 3-3",
  za: "M4 6h3 M4 12h5 M4 18h7 M16 5v14 M13 8l3-3 3 3",
  preencherBaixo: "M12 4v14 M7 13l5 5 5-5 M5 21h14",
  direita: "M4 12h14 M13 7l5 5-5 5 M21 5v14",
  congelar: "M3 4h18v16H3z M3 10h18 M9 10v10",
  ocultar: "M3 12s4-7 9-7 9 7 9 7-4 7-9 7-9-7-9-7z M4 4l16 16",
  reexibir: "M3 12s4-7 9-7 9 7 9 7-4 7-9 7-9-7-9-7z M12 9a3 3 0 100 6 3 3 0 000-6",
  larguras: "M4 12h16 M7 9l-3 3 3 3 M17 9l3 3-3 3 M12 4v16",
  alturas: "M12 4v16 M9 7l3-3 3 3 M9 17l3 3 3-3 M4 12h16",
  grade: "M3 3h18v18H3z M3 9h18 M3 15h18 M9 3v18 M15 3v18",
  cabecalhos: "M3 3h18v18H3z M3 9h18 M9 3v18",
  tema: "M21 13A9 9 0 1111 3a7 7 0 0010 10z",
  borda: "M4 4h16v16H4z M4 12h16 M12 4v16",
  balde: "M5 11l6-6 8 8-6 6z M19 16s2 2.5 2 4a2 2 0 01-4 0c0-1.500 2-4 2-4z",
  seta: "M7 10l5 5 5-5",
  maisFonte: "M4 18l5-12 5 12 M6 14h6 M17 8v6 M14 11h6",
  menosFonte: "M4 18l5-12 5 12 M6 14h6 M14 11h6",
};

function icone(nome: string, tam: number): SVGElement {
  const s = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  s.setAttribute("viewBox", "0 0 24 24");
  s.setAttribute("width", String(tam));
  s.setAttribute("height", String(tam));
  s.setAttribute("fill", "none");
  s.setAttribute("stroke", "currentColor");
  s.setAttribute("stroke-width", "1.7");
  s.setAttribute("stroke-linecap", "round");
  s.setAttribute("stroke-linejoin", "round");
  const p = document.createElementNS("http://www.w3.org/2000/svg", "path");
  p.setAttribute("d", ICONES[nome] ?? "");
  s.append(p);
  return s;
}

interface OpcoesBotao {
  icone?: string;
  texto?: string; // glifo de texto no lugar do ícone (N, I, S…)
  rotulo?: string; // texto ao lado/embaixo
  grande?: boolean;
  seta?: boolean;
}

function botao(nome: string, titulo: string, aoClicar: (e: MouseEvent) => void, o: OpcoesBotao = {}): HTMLButtonElement {
  const b = document.createElement("button");
  b.type = "button";
  b.title = titulo;
  b.setAttribute("aria-label", nome);
  const grande = !!o.grande;
  Object.assign(b.style, {
    border: "1px solid transparent", background: "transparent", borderRadius: "4px", font: "inherit",
    color: v("botaoTexto"), cursor: "pointer", whiteSpace: "nowrap", display: "flex", alignItems: "center", justifyContent: "center",
    flexDirection: grande ? "column" : "row", gap: grande ? "2px" : "4px", padding: grande ? "4px 8px" : "3px 5px", minWidth: grande ? "46px" : "24px", height: grande ? "" : "24px",
  });
  if (o.icone) b.append(icone(o.icone, grande ? 28 : 16));
  if (o.texto) {
    const t = document.createElement("span");
    t.textContent = o.texto;
    t.style.minWidth = "12px";
    b.append(t);
  }
  if (o.rotulo) {
    const r = document.createElement("span");
    r.textContent = o.rotulo;
    r.style.fontSize = grande ? "11px" : "12px";
    r.dataset.rotulo = "1";
    b.append(r);
  }
  if (o.seta) {
    const s = icone("seta", 10);
    s.style.opacity = "0.7";
    b.append(s);
  }
  b.addEventListener("mouseenter", () => { if (!b.disabled) b.style.background = v("hover"); });
  b.addEventListener("mouseleave", () => { b.style.background = b.dataset.ativo === "1" ? v("marcado") : "transparent"; });
  b.addEventListener("click", aoClicar);
  return b;
}

function seletor(titulo: string, opcoes: Array<[string, string]>, aoMudar: (valor: string) => void, largura = "auto"): HTMLSelectElement {
  const s = document.createElement("select");
  s.title = titulo;
  s.setAttribute("aria-label", titulo);
  Object.assign(s.style, { border: `1px solid ${v("borda")}`, background: v("fundo"), color: v("botaoTexto"), borderRadius: "4px", padding: "2px 3px", font: "inherit", height: "24px", width: largura, maxWidth: "150px" });
  for (const [rotulo, valor] of opcoes) s.append(new Option(rotulo, valor));
  s.addEventListener("change", () => aoMudar(s.value));
  return s;
}

const linha = (...itens: HTMLElement[]): HTMLElement => {
  const d = document.createElement("div");
  Object.assign(d.style, { display: "flex", gap: "2px", alignItems: "center" });
  d.append(...itens);
  return d;
};

const coluna = (...itens: HTMLElement[]): HTMLElement => {
  const d = document.createElement("div");
  Object.assign(d.style, { display: "flex", flexDirection: "column", gap: "4px", justifyContent: "center" });
  d.append(...itens);
  return d;
};

function grupo(...itens: HTMLElement[]): HTMLElement {
  const g = document.createElement("div");
  Object.assign(g.style, { display: "flex", gap: "4px", alignItems: "center", padding: "0 8px", borderRight: `1px solid ${v("borda")}` });
  g.append(...itens);
  return g;
}

type ItemMenu = [string, () => void] | "-";

export type AcaoTabela = { estilo: string } | "criar" | "totais" | "zebradas" | "primeira" | "ultima" | "remover";
export interface EstadoTabela {
  nome: string;
  totais: boolean;
  zebradas: boolean;
  primeira: boolean;
  ultima: boolean;
}

export function criarFaixa(a: AcoesFaixa): Faixa {
  const raiz = document.createElement("div");
  Object.assign(raiz.style, { background: v("faixaBg"), borderBottom: `1px solid ${v("faixaBorda")}`, font: "12px system-ui, sans-serif", color: v("botaoTexto"), padding: "4px 8px 8px" });
  const abas = document.createElement("div");
  Object.assign(abas.style, { display: "flex", gap: "2px", padding: "0 4px 4px" });
  const cartao = document.createElement("div");
  Object.assign(cartao.style, { display: "flex", alignItems: "center", padding: "6px 4px", minHeight: "64px", overflowX: "auto", overflowY: "hidden", background: v("fundo"), border: `1px solid ${v("borda")}`, borderRadius: "10px" });

  // ---- menus suspensos
  let menuAberto: HTMLElement | null = null;
  const fecharMenu = (): void => {
    menuAberto?.remove();
    menuAberto = null;
  };
  const abrirPopup = (ancora: HTMLElement, conteudo: HTMLElement): void => {
    fecharMenu();
    const r = ancora.getBoundingClientRect();
    Object.assign(conteudo.style, { position: "fixed", left: `${r.left}px`, top: `${r.bottom + 2}px`, zIndex: "50", background: v("fundo"), border: `1px solid ${v("borda")}`, borderRadius: "6px", boxShadow: "0 4px 14px rgba(0,0,0,.2)", padding: "4px", font: "12px system-ui, sans-serif", color: v("botaoTexto") });
    raiz.append(conteudo);
    menuAberto = conteudo;
    const fora = (e: Event): void => {
      if (menuAberto && !menuAberto.contains(e.target as Node)) {
        fecharMenu();
        document.removeEventListener("pointerdown", fora, true);
      }
    };
    setTimeout(() => document.addEventListener("pointerdown", fora, true), 0);
  };
  const menu = (ancora: HTMLElement, itens: ItemMenu[]): void => {
    const m = document.createElement("div");
    m.style.minWidth = "170px";
    for (const it of itens) {
      if (it === "-") {
        const s = document.createElement("div");
        s.style.cssText = `height:1px;margin:4px 0;background:${v("borda")}`;
        m.append(s);
        continue;
      }
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = it[0];
      Object.assign(b.style, { display: "block", width: "100%", textAlign: "left", border: "none", background: "transparent", color: "inherit", font: "inherit", padding: "5px 10px", borderRadius: "4px", cursor: "pointer" });
      b.addEventListener("mouseenter", () => (b.style.background = v("hover")));
      b.addEventListener("mouseleave", () => (b.style.background = "transparent"));
      b.addEventListener("click", () => {
        fecharMenu();
        it[1]();
        ed?.devolverFoco();
      });
      m.append(b);
    }
    abrirPopup(ancora, m);
  };
  const paleta = (ancora: HTMLElement, aoEscolher: (cor: string | null) => void, semCor: string | null): void => {
    const m = document.createElement("div");
    const grade = document.createElement("div");
    grade.style.cssText = "display:grid;grid-template-columns:repeat(12,18px);gap:3px;padding:4px";
    for (const c of CORES_DA_FAIXA) {
      const s = document.createElement("button");
      s.type = "button";
      s.title = c;
      s.style.cssText = `width:18px;height:18px;border:1px solid ${v("borda")};border-radius:3px;background:${c};cursor:pointer;padding:0`;
      s.addEventListener("click", () => {
        fecharMenu();
        aoEscolher(c);
        ed?.devolverFoco();
      });
      grade.append(s);
    }
    m.append(grade);
    if (semCor !== null) {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = semCor;
      Object.assign(b.style, { display: "block", width: "100%", textAlign: "left", border: "none", background: "transparent", color: "inherit", font: "inherit", padding: "5px 8px", cursor: "pointer" });
      b.addEventListener("click", () => {
        fecharMenu();
        aoEscolher(null);
        ed?.devolverFoco();
      });
      m.append(b);
    }
    const personalizada = document.createElement("input");
    personalizada.type = "color";
    personalizada.title = "Outra cor";
    personalizada.style.cssText = "width:100%;height:24px;border:none;padding:0;margin-top:2px;background:transparent";
    personalizada.addEventListener("change", () => {
      fecharMenu();
      aoEscolher(personalizada.value);
      ed?.devolverFoco();
    });
    m.append(personalizada);
    abrirPopup(ancora, m);
  };

  const ed = a.edicao;
  const depois = (f: () => void) => () => {
    f();
    ed?.devolverFoco();
  };

  // ---- controles que precisam de estado
  const bCopiar = botao("Copiar", "Copia a seleção (Ctrl+C)", a.copiar, { icone: "copiar" });
  const bColunas = botao("Ajustar colunas", "Ajusta a largura de todas as colunas ao conteúdo", a.ajustarColunas, { icone: "larguras", grande: true, rotulo: "Ajustar colunas" });
  const bLinhas = botao("Ajustar linhas", "Ajusta a altura de todas as linhas ao conteúdo", a.ajustarLinhas, { icone: "alturas", grande: true, rotulo: "Ajustar linhas" });
  const bMenos = botao("−", "Diminuir zoom", a.zoomMenos, { texto: "−" });
  const bZoom = botao("100%", "Voltar para 100%", a.zoom100, { texto: "100%" });
  bZoom.style.minWidth = "52px";
  const bMais = botao("+", "Aumentar zoom", a.zoomMais, { texto: "+" });
  const bGrade = botao("Linhas de grade", "Mostra ou esconde as linhas de grade", a.alternarGrade, { icone: "grade", grande: true, rotulo: "Linhas de grade" });
  const bCab = botao("Cabeçalhos", "Mostra ou esconde as letras das colunas e os números das linhas", a.alternarCabecalhos, { icone: "cabecalhos", grande: true, rotulo: "Cabeçalhos" });
  const bBarra = botao("Barra de fórmulas", "Mostra ou esconde a barra com o conteúdo da célula", a.alternarBarraDeFormula, { texto: "fx", grande: true, rotulo: "Barra de fórmulas" });
  const bTema = botao("Tema escuro", "Alterna entre o tema claro e o escuro", a.alternarTema, { icone: "tema", grande: true, rotulo: "Tema escuro" });
  const bImprimir = botao("Imprimir", "Imprime a aba ou salva em PDF (Ctrl+P). Usa a área de impressão, se houver", a.imprimir, { icone: "imprimir", grande: true, rotulo: "Imprimir" });
  const bCongelar = botao("Congelar painéis", "Mantém visíveis as linhas acima e as colunas à esquerda da célula selecionada", a.alternarCongelar, { icone: "congelar", grande: true, rotulo: "Congelar painéis" });

  const ctl: Partial<Record<"desfazer" | "refazer" | "n" | "i" | "u" | "t" | "esq" | "cen" | "dir" | "topo" | "meio" | "baixo" | "quebra" | "mesclar" | "pincel", HTMLButtonElement>> & {
    fonte?: HTMLSelectElement; tamanho?: HTMLSelectElement; formato?: HTMLSelectElement; barraFonte?: HTMLElement; barraFundo?: HTMLElement;
  } = {};
  const dependemDeSelecao: HTMLButtonElement[] = [];
  const g = (b: HTMLButtonElement): HTMLButtonElement => {
    dependemDeSelecao.push(b);
    return b;
  };

  let inicio: HTMLElement[] = [];
  let dados: HTMLElement[] = [];
  let inserir: HTMLElement[] = [];
  let layout: HTMLElement[] = [];
  if (ed) {
    ctl.desfazer = botao("Desfazer", "Desfaz a última alteração (Ctrl+Z)", depois(ed.desfazer), { icone: "desfazer" });
    ctl.refazer = botao("Refazer", "Refaz o que foi desfeito (Ctrl+Y)", depois(ed.refazer), { icone: "refazer" });
    const salvar = botao("Salvar .xlsx", "Baixa a planilha como arquivo do Excel (Ctrl+S)", depois(ed.salvar), { icone: "salvar" });
    const colar = g(botao("Colar", "Cola o que está na área de transferência (Ctrl+V)", depois(ed.colar), { icone: "colar", grande: true, rotulo: "Colar" }));
    const recortar = g(botao("Recortar", "Recorta a seleção (Ctrl+X)", depois(ed.recortar), { icone: "recortar" }));
    ctl.pincel = g(botao("Pincel de formatação", "Copia a formatação da célula e aplica na próxima seleção", depois(ed.pincel), { icone: "pincel" }));
    dependemDeSelecao.push(bCopiar);

    ctl.fonte = seletor("Fonte", FONTES_DA_FAIXA.map((f) => [f, f] as [string, string]), (x) => {
      if (x !== "__computador") return depois(() => ed.fonte(x))();
      ctl.fonte!.value = fonteAtual;
      ed.fontesDoComputador(); // direto do evento: o navegador só pede permissão a partir de um clique
    }, "118px");
    ctl.tamanho = seletor("Tamanho da fonte", TAMANHOS_DA_FAIXA.map((n) => [String(n), String(n)] as [string, string]), (x) => depois(() => ed.tamanho(Number(x)))(), "52px");
    const maisF = g(botao("Aumentar fonte", "Aumenta o tamanho da fonte", depois(() => ed.tamanhoPasso(1)), { icone: "maisFonte" }));
    const menosF = g(botao("Diminuir fonte", "Diminui o tamanho da fonte", depois(() => ed.tamanhoPasso(-1)), { icone: "menosFonte" }));
    ctl.n = g(botao("Negrito", "Negrito (Ctrl+B)", depois(() => ed.alternar("negrito")), { texto: "N" }));
    ctl.n.style.fontWeight = "700";
    ctl.i = g(botao("Itálico", "Itálico (Ctrl+I)", depois(() => ed.alternar("italico")), { texto: "I" }));
    ctl.i.style.fontStyle = "italic";
    ctl.u = g(botao("Sublinhado", "Sublinhado (Ctrl+U)", depois(() => ed.alternar("sublinhado")), { texto: "S" }));
    ctl.u.style.textDecoration = "underline";
    ctl.t = g(botao("Tachado", "Tachado", depois(() => ed.alternar("tachado")), { texto: "T" }));
    ctl.t.style.textDecoration = "line-through";
    const bBordas = g(botao("Bordas", "Bordas", (e) => menu(e.currentTarget as HTMLElement, [["Todas as bordas", () => ed.bordas("todas")], ["Contorno", () => ed.bordas("contorno")], ["Sem bordas", () => ed.bordas("nenhuma")]]), { icone: "borda", seta: true }));
    const comBarra = (b: HTMLButtonElement, cor: string): HTMLElement => {
      const barra = document.createElement("span");
      barra.style.cssText = `display:block;height:3px;width:16px;background:${cor};border-radius:1px;margin-top:1px`;
      b.style.flexDirection = "column";
      b.style.height = "28px";
      b.style.gap = "0";
      b.append(barra);
      return barra;
    };
    const bFundo = g(botao("Cor de preenchimento", "Cor de preenchimento", (e) => paleta(e.currentTarget as HTMLElement, (c) => ed.corFundo(c), "Sem preenchimento"), { icone: "balde", seta: false }));
    ctl.barraFundo = comBarra(bFundo, "#ffff00");
    const bCorFonte = g(botao("Cor da fonte", "Cor da fonte", (e) => paleta(e.currentTarget as HTMLElement, (c) => c && ed.corFonte(c), null), { texto: "A" }));
    bCorFonte.style.fontWeight = "700";
    ctl.barraFonte = comBarra(bCorFonte, "#ff0000");

    ctl.topo = g(botao("Alinhar em cima", "Alinhar em cima", depois(() => ed.alinharV("top")), { icone: "topo" }));
    ctl.meio = g(botao("Centralizar verticalmente", "Alinhar no meio", depois(() => ed.alinharV("center")), { icone: "meio" }));
    ctl.baixo = g(botao("Alinhar embaixo", "Alinhar embaixo", depois(() => ed.alinharV("bottom")), { icone: "baixo" }));
    ctl.quebra = g(botao("Quebrar texto", "Quebra o texto em várias linhas dentro da célula", depois(ed.quebra), { icone: "quebra", rotulo: "Quebrar texto" }));
    const mOrientar = g(botao("Orientação e recuo do texto", "Orientação do texto (inclinado, vertical) e recuo", (e) => menu(e.currentTarget as HTMLElement, [
      ["Aumentar recuo", () => ed.recuo(1)], ["Diminuir recuo", () => ed.recuo(-1)], "-",
      ["Horizontal", () => ed.orientar(0)], ["Ângulo no sentido anti-horário", () => ed.orientar(45)], ["Ângulo no sentido horário", () => ed.orientar(-45)],
      ["Texto vertical (empilhado)", () => ed.orientar(255)], ["Girar texto para cima", () => ed.orientar(90)], ["Girar texto para baixo", () => ed.orientar(-90)],
    ]), { icone: "orientacaoTexto" }));
    ctl.esq = g(botao("Alinhar à esquerda", "Alinhar à esquerda", depois(() => ed.alinharH("left")), { icone: "esq" }));
    ctl.cen = g(botao("Centralizar", "Centralizar", depois(() => ed.alinharH("center")), { icone: "cen" }));
    ctl.dir = g(botao("Alinhar à direita", "Alinhar à direita", depois(() => ed.alinharH("right")), { icone: "dir" }));
    ctl.mesclar = g(botao("Mesclar", "Une as células selecionadas (ou desfaz a união)", depois(ed.mesclar), { icone: "mesclar", rotulo: "Mesclar e centralizar" }));

    ctl.formato = seletor("Formato do número", [...FORMATOS_DA_FAIXA, ["Personalizado", "__outro"]], (x) => {
      if (x !== "__outro") depois(() => ed.formato(x))();
    }, "150px");
    const moeda = g(botao("Moeda", "Formato de moeda (R$)", depois(() => ed.formato('"R$" #,##0.00')), { texto: "R$" }));
    const pct = g(botao("Porcentagem", "Estilo de porcentagem", depois(() => ed.formato("0%")), { texto: "%" }));
    const mil = g(botao("Separador de milhar", "Separador de milhar", depois(() => ed.formato("#,##0.00")), { texto: "," }));
    const maisC = g(botao("Aumentar casas decimais", "Aumentar casas decimais", depois(() => ed.casas(1)), { texto: "+.0" }));
    const menosC = g(botao("Diminuir casas decimais", "Diminuir casas decimais", depois(() => ed.casas(-1)), { texto: "−.0" }));

    const mInserir = g(botao("Inserir", "Inserir linhas ou colunas", (e) => menu(e.currentTarget as HTMLElement, [["Inserir linha acima", () => ed.estrutura("inserirLinha")], ["Inserir coluna à esquerda", () => ed.estrutura("inserirColuna")]]), { icone: "maisLinha", rotulo: "Inserir", seta: true }));
    const mExcluir = g(botao("Excluir", "Excluir linhas ou colunas", (e) => menu(e.currentTarget as HTMLElement, [["Excluir linhas", () => ed.estrutura("excluirLinha")], ["Excluir colunas", () => ed.estrutura("excluirColuna")]]), { icone: "menosLinha", rotulo: "Excluir", seta: true }));
    const galeria = (ancora: HTMLElement): void => {
      const itens: ItemMenu[] = [];
      let grupoAtual = "";
      for (const x of ESTILOS_PRONTOS) {
        if (x.grupo !== grupoAtual) {
          if (grupoAtual) itens.push("-");
          grupoAtual = x.grupo;
        }
        itens.push([x.nome, () => ed.estiloPronto(x.nome)]);
      }
      menu(ancora, itens);
    };
    const mFormato = g(botao("Formatar", "Tamanho, ocultar, reexibir e estilos de célula", (e) => { const ancora = e.currentTarget as HTMLElement; menu(ancora, [["Estilos de célula…", () => galeria(ancora)], "-", ["Ajustar largura das colunas", a.ajustarColunas], ["Ajustar altura das linhas", a.ajustarLinhas], "-", ["Ocultar linhas", () => ed.ocultar("linhas", true)], ["Reexibir linhas", () => ed.ocultar("linhas", false)], ["Ocultar colunas", () => ed.ocultar("colunas", true)], ["Reexibir colunas", () => ed.ocultar("colunas", false)]]); }, { icone: "larguras", rotulo: "Formatar", seta: true }));

    const soma = g(botao("Soma automática", "Soma automática (Σ)", depois(ed.autoSoma), { texto: "Σ", seta: false }));
    soma.style.fontSize = "16px";
    const mPreencher = g(botao("Preencher", "Preencher para baixo ou à direita", (e) => menu(e.currentTarget as HTMLElement, [["Para baixo (Ctrl+D)", () => ed.preencher("baixo")], ["À direita (Ctrl+R)", () => ed.preencher("direita")]]), { icone: "preencherBaixo", seta: true }));
    const mLimpar = g(botao("Limpar", "Limpar", (e) => menu(e.currentTarget as HTMLElement, [["Limpar tudo", () => ed.limpar("tudo")], ["Limpar conteúdo (Delete)", () => ed.limpar("conteudo")], ["Limpar formatos", () => ed.limpar("formatos")]]), { icone: "limpar", seta: true }));
    const mCondicional = g(botao("Formatação condicional", "Realça células conforme o valor", (e) => menu(e.currentTarget as HTMLElement, [
      ["Maior que…", () => ed.condicional("maior")], ["Menor que…", () => ed.condicional("menor")], ["Entre…", () => ed.condicional("entre")], ["Igual a…", () => ed.condicional("igual")], ["Texto que contém…", () => ed.condicional("contem")], ["Valores duplicados", () => ed.condicional("duplicados")], "-",
      ["10 maiores", () => ed.condicional("top10")], ["Acima da média", () => ed.condicional("acimaMedia")], "-",
      ["Barras de dados", () => ed.condicional("barras")], ["Escala de cores", () => ed.condicional("escala")], ["Conjunto de ícones", () => ed.condicional("icones")], "-",
      ["Limpar regras da seleção", () => ed.limparCondicional("selecao")], ["Limpar regras da planilha", () => ed.limparCondicional("planilha")],
    ]), { icone: "condicional", seta: true }));
    const itensTabela = (): ItemMenu[] => {
      const t = ed.estadoTabela();
      const estilos: ItemMenu[] = ESTILOS_DE_TABELA.map(([nome, rotulo]) => [rotulo, () => ed.tabela({ estilo: nome })]);
      if (!t) return estilos;
      const marca = (x: boolean, r: string): string => `${x ? "✓ " : "    "}${r}`;
      return [...estilos, "-", [marca(t.totais, "Linha de totais"), () => ed.tabela("totais")], [marca(t.zebradas, "Linhas em faixas"), () => ed.tabela("zebradas")], [marca(t.primeira, "Primeira coluna em negrito"), () => ed.tabela("primeira")], [marca(t.ultima, "Última coluna em negrito"), () => ed.tabela("ultima")], "-", [`Converter ${t.nome} em intervalo`, () => ed.tabela("remover")]];
    };
    const mTabela = g(botao("Formatar como tabela", "Formatar como tabela: cabeçalho, filtro e linhas em faixas (Ctrl+T)", (e) => menu(e.currentTarget as HTMLElement, itensTabela()), { icone: "tabela" }));
    const mOrdenar = g(botao("Classificar e filtrar", "Classificar", (e) => menu(e.currentTarget as HTMLElement, [["Classificar de A a Z", () => ed.ordenar(true)], ["Classificar de Z a A", () => ed.ordenar(false)], ["Classificação personalizada…", () => ed.ordenarPersonalizado()], "-", ["Filtro (Ctrl+Shift+L)", () => ed.filtro()], ["Localizar (Ctrl+F)", () => ed.localizar(false)], ["Substituir (Ctrl+H)", () => ed.localizar(true)]]), { icone: "az", rotulo: "Classificar", grande: true, seta: true }));

    inicio = [
      grupo(colar, coluna(linha(recortar, bCopiar), linha(ctl.pincel))),
      grupo(coluna(linha(ctl.fonte, ctl.tamanho, maisF, menosF), linha(ctl.n, ctl.i, ctl.u, ctl.t, bBordas, bFundo, bCorFonte))),
      grupo(coluna(linha(ctl.topo, ctl.meio, ctl.baixo, ctl.quebra, mOrientar), linha(ctl.esq, ctl.cen, ctl.dir, ctl.mesclar))),
      grupo(coluna(linha(ctl.formato), linha(moeda, pct, mil, maisC, menosC))),
      grupo(coluna(mInserir, mExcluir, mFormato)),
      grupo(coluna(linha(soma, mPreencher, mTabela), linha(mLimpar, mCondicional)), mOrdenar),
    ];
    const grandes = (rot: string, titulo: string, ic: string, acao: () => void): HTMLButtonElement => g(botao(rot, titulo, depois(acao), { icone: ic, grande: true, rotulo: rot }));
    dados = [
      grupo(
        grandes("Validação", "Limita o que pode ser digitado nas células selecionadas (lista suspensa, números, datas...)", "validar", () => ed.validacao()),
        g(botao("Remover validação", "Tira a validação das células selecionadas", depois(() => ed.limparValidacao()), { rotulo: "Remover" })),
      ),
      grupo(grandes("Nomes", "Gerenciador de nomes: lista, cria, troca e exclui nomes definidos (Ctrl+F3)", "nomes", () => ed.nomes())),
      grupo(
        g(botao("Agrupar", "Agrupa as linhas ou colunas selecionadas: dá para recolher e expandir o grupo", (e) => menu(e.currentTarget as HTMLElement, [["Agrupar linhas selecionadas", () => ed.grupo("agruparLinhas")], ["Agrupar colunas selecionadas", () => ed.grupo("agruparColunas")]]), { icone: "tabela", grande: true, rotulo: "Agrupar", seta: true })),
        g(botao("Desagrupar", "Tira um nível de agrupamento das linhas ou colunas selecionadas", (e) => menu(e.currentTarget as HTMLElement, [["Desagrupar linhas selecionadas", () => ed.grupo("desagruparLinhas")], ["Desagrupar colunas selecionadas", () => ed.grupo("desagruparColunas")]]), { icone: "tabela", grande: true, rotulo: "Desagrupar", seta: true })),
        g(botao("Mostrar nível", "Mostra só até um nível dos grupos (1 = tudo recolhido)", (e) => {
          const n = ed.niveisDeGrupo();
          const itens: ItemMenu[] = [];
          for (const eixo of ["linhas", "colunas"] as const) {
            if (!n[eixo]) continue;
            if (itens.length) itens.push("-");
            for (let i = 1; i <= n[eixo] + 1; i++) itens.push([`Nível ${i} das ${eixo}`, () => ed.grupo({ nivel: eixo, n: i })]);
          }
          menu(e.currentTarget as HTMLElement, itens.length ? itens : [["Nenhum grupo ainda", () => undefined]]);
        }, { icone: "tabela", grande: true, rotulo: "Nível", seta: true })),
      ),
      grupo(grandes("Filtro", "Liga ou desliga o filtro na tabela selecionada (Ctrl+Shift+L)", "funil", () => ed.filtro()), grandes("Localizar", "Localizar e substituir (Ctrl+F / Ctrl+H)", "lupa", () => ed.localizar(true))),
      grupo(grandes("Classificar A→Z", "Ordena as linhas da seleção pela coluna da célula ativa, do menor para o maior", "az", () => ed.ordenar(true)), grandes("Classificar Z→A", "Ordena as linhas da seleção pela coluna da célula ativa, do maior para o menor", "za", () => ed.ordenar(false)), grandes("Personalizada", "Classifica por mais de uma coluna (ex.: setor e depois nome)", "az", () => ed.ordenarPersonalizado())),
      grupo(grandes("Para baixo", "Repete a primeira linha da seleção nas outras (Ctrl+D)", "preencherBaixo", () => ed.preencher("baixo")), grandes("À direita", "Repete a primeira coluna da seleção nas outras (Ctrl+R)", "direita", () => ed.preencher("direita"))),
    ];
    inserir = [
      grupo(grandes("Tabela", "Transforma a seleção em tabela, com cabeçalho e filtro (Ctrl+T)", "tabela", () => ed.tabela("criar")), grandes("Imagem", "Insere uma imagem do computador na célula ativa", "imagem", () => ed.imagem())),
      grupo(grandes("Link", "Liga a célula a um site, e-mail ou outra parte da planilha (Ctrl+K)", "link", () => ed.link()), grandes("Nota", "Escreve uma nota na célula; o triângulo vermelho mostra que ela tem nota (Shift+F2)", "nota", () => ed.comentario())),
      grupo(
        grandes("Colunas", "Gráfico de colunas com os dados selecionados", "gColuna", () => ed.grafico("coluna")),
        grandes("Barras", "Gráfico de barras com os dados selecionados", "gBarra", () => ed.grafico("barra")),
        grandes("Linhas", "Gráfico de linhas com os dados selecionados", "gLinha", () => ed.grafico("linha")),
        grandes("Áreas", "Gráfico de áreas com os dados selecionados", "gArea", () => ed.grafico("area")),
        grandes("Pizza", "Gráfico de pizza com os dados selecionados", "gPizza", () => ed.grafico("pizza")),
        grandes("Dispersão", "Gráfico de dispersão (X e Y) com os dados selecionados", "gDispersao", () => ed.grafico("dispersao")),
      ),
    ];
    const pagina = (rot: string, titulo: string, ic: string, itens: () => ItemMenu[]): HTMLButtonElement =>
      g(botao(rot, titulo, (e) => menu(e.currentTarget as HTMLElement, itens()), { icone: ic, grande: true, rotulo: rot }));
    const configPagina = grupo(
      pagina("Orientação", "Página em pé (retrato) ou deitada (paisagem)", "orientacao", () => [["Retrato", () => ed.pagina("retrato")], ["Paisagem", () => ed.pagina("paisagem")]]),
      pagina("Área de impressão", "Imprime só as células selecionadas", "area", () => [["Definir área de impressão", () => ed.pagina("area")], ["Limpar área de impressão", () => ed.pagina("limparArea")]]),
      pagina("Imprimir títulos", "Repete linhas no alto de cada página impressa", "tabela", () => [["Repetir as linhas selecionadas", () => ed.pagina("repetir")], ["Não repetir linhas", () => ed.pagina("limparRepetir")]]),
      grandes("Margens e papel", "Margens da página e tamanho do papel (A4, Carta…)", "area", () => ed.pagina("margens")),
      grandes("Cabeçalho e rodapé", "Texto no alto e no pé de cada página impressa: número da página, data, nome da aba…", "area", () => ed.pagina("cabecalho")),
      grandes("Ajustar à largura", "Encolhe para caber na largura de uma página (clique de novo para desfazer)", "direita", () => ed.pagina("ajustar")),
    );
    layout = [
      configPagina,
      grupo(grandes("Ocultar linhas", "Esconde as linhas da seleção", "ocultar", () => ed.ocultar("linhas", true)), grandes("Reexibir linhas", "Mostra as linhas ocultas ao redor da seleção", "reexibir", () => ed.ocultar("linhas", false)), grandes("Ocultar colunas", "Esconde as colunas da seleção", "ocultar", () => ed.ocultar("colunas", true)), grandes("Reexibir colunas", "Mostra as colunas ocultas ao redor da seleção", "reexibir", () => ed.ocultar("colunas", false))),
    ];
    // "Salvar" fica no começo do Início, antes do restante
    inicio.unshift(grupo(salvar, coluna(ctl.desfazer, ctl.refazer)));
  } else inicio = [grupo(bCopiar)];

  layout = [grupo(bImprimir), ...layout.slice(0, ed ? 1 : 0), grupo(bCongelar), grupo(bColunas, bLinhas), ...layout.slice(ed ? 1 : 0)];
  const exibir = [grupo(bMenos, bZoom, bMais), grupo(bGrade, bCab, bBarra), grupo(bTema)];

  const nomes = ["Início", ...(ed ? ["Inserir", "Dados"] : []), "Layout", "Exibir"];
  const paineis = [inicio, ...(ed ? [inserir, dados] : []), layout, exibir];
  const botoesAba = nomes.map((nome, i) => {
    const b = document.createElement("button");
    b.type = "button";
    b.textContent = nome;
    Object.assign(b.style, { border: "none", background: "transparent", padding: "4px 10px", font: "inherit", cursor: "pointer", borderBottom: "2px solid transparent", borderRadius: "0" });
    b.addEventListener("click", () => mostrar(i));
    return b;
  });
  function mostrar(i: number): void {
    fecharMenu();
    botoesAba.forEach((b, k) => {
      b.style.color = k === i ? v("botaoTexto") : v("abaTexto");
      b.style.fontWeight = k === i ? "700" : "400";
      b.style.borderBottom = k === i ? `2px solid ${v("botaoTexto")}` : "2px solid transparent";
    });
    cartao.replaceChildren(...paineis[i]!);
    const ultimo = cartao.lastElementChild as HTMLElement | null;
    if (ultimo) ultimo.style.borderRight = "none";
  }
  abas.append(...botoesAba);
  raiz.append(abas, cartao);
  mostrar(0);

  const marcar = (b: HTMLButtonElement | undefined, ligado: boolean): void => {
    if (!b) return;
    b.dataset.ativo = ligado ? "1" : "0";
    b.style.background = ligado ? v("marcado") : "transparent";
    b.style.borderColor = ligado ? v("marcadoBorda") : "transparent";
  };
  const habilitar = (b: HTMLButtonElement | undefined, ok: boolean): void => {
    if (!b) return;
    b.disabled = !ok;
    b.style.opacity = ok ? "1" : "0.45";
  };
  let fonteAtual = "Calibri";
  let chaveDasFontes = "";
  const montarFontes = (x: EstadoEdicao): void => {
    fonteAtual = x.fonte;
    const todas = [...FONTES_DA_FAIXA, ...FONTES_GRATUITAS, ...x.fontesLocais];
    const extra = todas.includes(x.fonte) ? "" : x.fonte;
    const chave = `${x.acessoAsFontes}|${x.fontesLocais.length}|${extra}`;
    if (chave === chaveDasFontes) return;
    chaveDasFontes = chave;
    const grupoDe = (rotulo: string, nomes: string[]): HTMLOptGroupElement => {
      const g = document.createElement("optgroup");
      g.label = rotulo;
      g.append(...nomes.map((n) => new Option(n, n)));
      return g;
    };
    const comuns = new Set(FONTES_DA_FAIXA);
    const itens: Node[] = [grupoDe("Comuns", [...(extra ? [extra] : []), ...FONTES_DA_FAIXA]), grupoDe("Gratuitas", FONTES_GRATUITAS.filter((f) => !comuns.has(f)))];
    if (x.acessoAsFontes === "liberado") itens.push(grupoDe("Deste computador", x.fontesLocais));
    else {
      const texto = x.acessoAsFontes === "pedir" ? "Usar fontes deste computador…" : x.acessoAsFontes === "negado" ? "Fontes do computador: permissão negada" : "Fontes do computador: precisa de Chrome/Edge e HTTPS";
      const o = new Option(texto, "__computador");
      o.disabled = x.acessoAsFontes !== "pedir";
      itens.push(o);
    }
    ctl.fonte!.replaceChildren(...itens);
  };
  return {
    el: raiz,
    atualizar(e) {
      bZoom.textContent = `${Math.round(e.zoom * 100)}%`;
      marcar(bGrade, e.grade);
      marcar(bCab, e.cabecalhos);
      marcar(bBarra, e.barraDeFormula);
      marcar(bTema, e.escuro);
      const rot = bCongelar.querySelector<HTMLElement>("[data-rotulo]");
      if (rot) rot.textContent = e.congelado ? "Descongelar painéis" : "Congelar painéis";
      habilitar(bCongelar, e.congelado || e.temSelecao);
      habilitar(bCopiar, e.temSelecao);
      const x = e.edicao;
      if (x && ed) {
        habilitar(ctl.desfazer, x.podeDesfazer);
        habilitar(ctl.refazer, x.podeRefazer);
        for (const b of dependemDeSelecao) habilitar(b, e.temSelecao);
        marcar(ctl.n, x.negrito);
        marcar(ctl.i, x.italico);
        marcar(ctl.u, x.sublinhado);
        marcar(ctl.t, x.tachado);
        marcar(ctl.esq, x.alinhamentoH === "left");
        marcar(ctl.cen, x.alinhamentoH === "center");
        marcar(ctl.dir, x.alinhamentoH === "right");
        marcar(ctl.topo, x.alinhamentoV === "top");
        marcar(ctl.meio, x.alinhamentoV === "center");
        marcar(ctl.baixo, x.alinhamentoV === "bottom");
        marcar(ctl.quebra, x.quebra);
        marcar(ctl.mesclar, x.mesclada);
        marcar(ctl.pincel, x.pincelAtivo);
        montarFontes(x);
        ctl.fonte!.value = x.fonte;
        if (!Array.from(ctl.tamanho!.options).some((o) => o.value === String(x.tamanho))) ctl.tamanho!.append(new Option(String(x.tamanho), String(x.tamanho)));
        ctl.tamanho!.value = String(x.tamanho);
        ctl.formato!.value = FORMATOS_DA_FAIXA.some(([, c]) => c === x.formato) ? x.formato : "__outro";
        if (ctl.barraFonte) ctl.barraFonte.style.background = x.corFonte;
        if (ctl.barraFundo) ctl.barraFundo.style.background = x.corFundo;
      }
    },
  };
}
