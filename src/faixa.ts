import { v } from "./tema";

/** Faixa de opções no estilo do Excel: abas, grupos, botões grandes com ícone. Só monta DOM e chama as ações. */

export interface AcoesEdicao {
  desfazer(): void;
  refazer(): void;
  salvar(): void;
  alternar(campo: "negrito" | "italico" | "sublinhado" | "tachado"): void;
  tamanho(n: number): void;
  corFonte(cor: string): void;
  corFundo(cor: string | null): void;
  alinharH(h: "left" | "center" | "right"): void;
  quebra(): void;
  formato(codigo: string): void;
  mesclar(): void;
  bordas(tipo: "todas" | "contorno" | "nenhuma"): void;
  estrutura(acao: "inserirLinha" | "excluirLinha" | "inserirColuna" | "excluirColuna"): void;
  limpar(): void;
  ordenar(crescente: boolean): void;
  preencher(sentido: "baixo" | "direita"): void;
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
  tamanho: number;
  alinhamentoH: string;
  quebra: boolean;
  formato: string;
  mesclada: boolean;
  corFonte: string;
  corFundo: string;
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
}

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
  salvar: "M5 3h11l3 3v15H5z M8 3v6h8V3 M8 21v-7h8v7",
  desfazer: "M9 14L4 9l5-5 M4 9h10a6 6 0 010 12h-3",
  refazer: "M15 14l5-5-5-5 M20 9H10a6 6 0 000 12h3",
  copiar: "M8 8h11v13H8z M5 16V3h11",
  esq: "M4 6h16 M4 10h10 M4 14h16 M4 18h10",
  cen: "M4 6h16 M7 10h10 M4 14h16 M7 18h10",
  dir: "M4 6h16 M10 10h10 M4 14h16 M10 18h10",
  quebra: "M4 6h16 M4 12h12a3 3 0 010 6h-4 M14 15l-2 3 2 3",
  mesclar: "M3 5h18v14H3z M12 5v4 M12 15v4 M8 12h8 M10 10l-2 2 2 2 M14 10l2 2-2 2",
  maisLinha: "M3 5h18v7H3z M12 15v6 M9 18h6",
  menosLinha: "M3 5h18v7H3z M9 18h6",
  maisColuna: "M4 3h8v18H4z M15 12h6 M18 9v6",
  menosColuna: "M4 3h8v18H4z M15 12h6",
  limpar: "M7 21h13 M5 15l9-9 5 5-6 6H8z",
  az: "M4 6h7 M4 12h5 M4 18h3 M16 5v14 M13 16l3 3 3-3",
  za: "M4 6h3 M4 12h5 M4 18h7 M16 5v14 M13 8l3-3 3 3",
  baixo: "M12 4v14 M7 13l5 5 5-5 M5 21h14",
  direita: "M4 12h14 M13 7l5 5-5 5 M21 5v14",
  congelar: "M3 4h18v16H3z M3 10h18 M9 10v10",
  ocultar: "M3 12s4-7 9-7 9 7 9 7-4 7-9 7-9-7-9-7z M4 4l16 16",
  reexibir: "M3 12s4-7 9-7 9 7 9 7-4 7-9 7-9-7-9-7z M12 9a3 3 0 100 6 3 3 0 000-6",
  larguras: "M4 12h16 M7 9l-3 3 3 3 M17 9l3 3-3 3 M12 4v16",
  alturas: "M12 4v16 M9 7l3-3 3 3 M9 17l3 3 3-3 M4 12h16",
  grade: "M3 3h18v18H3z M3 9h18 M3 15h18 M9 3v18 M15 3v18",
  cabecalhos: "M3 3h18v18H3z M3 9h18 M9 3v18",
  zoom: "M11 4a7 7 0 100 14 7 7 0 000-14z M21 21l-5-5",
  tema: "M21 13A9 9 0 1111 3a7 7 0 0010 10z",
  borda: "M4 4h16v16H4z M4 12h16 M12 4v16",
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
  grande?: boolean;
  marcavel?: boolean;
}

function botao(rotulo: string, titulo: string, aoClicar: () => void, o: OpcoesBotao = {}): HTMLButtonElement {
  const b = document.createElement("button");
  b.type = "button";
  b.title = titulo;
  b.setAttribute("aria-label", rotulo);
  const grande = !!o.grande;
  Object.assign(b.style, {
    border: "1px solid transparent", background: "transparent", borderRadius: "3px", font: "inherit",
    color: v("botaoTexto"), cursor: "pointer", whiteSpace: "nowrap", display: "flex", alignItems: "center", justifyContent: "center",
    flexDirection: grande ? "column" : "row", gap: grande ? "3px" : "5px", padding: grande ? "4px 8px" : "3px 6px", minWidth: grande ? "52px" : "0",
  });
  if (o.icone) b.append(icone(o.icone, grande ? 26 : 16));
  if (o.texto) {
    const t = document.createElement("span");
    t.textContent = o.texto;
    t.style.minWidth = "14px";
    b.append(t);
  }
  if (rotulo && (grande || !o.icone)) {
    const r = document.createElement("span");
    r.textContent = rotulo;
    r.style.fontSize = grande ? "11px" : "12px";
    r.dataset.rotulo = "1";
    if (!o.texto) b.append(r);
  }
  b.addEventListener("mouseenter", () => { if (!b.disabled) b.style.background = v("hover"); });
  b.addEventListener("mouseleave", () => { b.style.background = b.dataset.ativo === "1" ? v("marcado") : "transparent"; });
  b.addEventListener("click", aoClicar);
  return b;
}

function seletor(titulo: string, opcoes: Array<[string, string]>, aoMudar: (valor: string) => void): HTMLSelectElement {
  const s = document.createElement("select");
  s.title = titulo;
  s.setAttribute("aria-label", titulo);
  Object.assign(s.style, { border: `1px solid ${v("borda")}`, background: v("fundo"), color: v("botaoTexto"), borderRadius: "3px", padding: "3px", font: "inherit", maxWidth: "150px" });
  for (const [rotulo, valor] of opcoes) s.append(new Option(rotulo, valor));
  s.addEventListener("change", () => aoMudar(s.value));
  return s;
}

function cor(titulo: string, inicial: string, aoMudar: (valor: string) => void): HTMLInputElement {
  const i = document.createElement("input");
  i.type = "color";
  i.title = titulo;
  i.setAttribute("aria-label", titulo);
  i.value = inicial;
  Object.assign(i.style, { width: "28px", height: "24px", padding: "0", border: `1px solid ${v("borda")}`, background: "transparent", cursor: "pointer" });
  i.addEventListener("change", () => aoMudar(i.value));
  return i;
}

const linha = (...itens: HTMLElement[]): HTMLElement => {
  const d = document.createElement("div");
  Object.assign(d.style, { display: "flex", gap: "2px", alignItems: "center" });
  d.append(...itens);
  return d;
};

const coluna = (...itens: HTMLElement[]): HTMLElement => {
  const d = document.createElement("div");
  Object.assign(d.style, { display: "flex", flexDirection: "column", gap: "3px", justifyContent: "center" });
  d.append(...itens);
  return d;
};

function grupo(titulo: string, ...itens: HTMLElement[]): HTMLElement {
  const g = document.createElement("div");
  Object.assign(g.style, { display: "flex", flexDirection: "column", borderRight: `1px solid ${v("borda")}`, padding: "0 8px", justifyContent: "space-between" });
  const corpo = document.createElement("div");
  Object.assign(corpo.style, { display: "flex", gap: "4px", alignItems: "stretch", flex: "1" });
  corpo.append(...itens);
  const rotulo = document.createElement("div");
  Object.assign(rotulo.style, { fontSize: "11px", color: v("rotulo"), textAlign: "center", padding: "2px 0", whiteSpace: "nowrap" });
  rotulo.textContent = titulo;
  g.append(corpo, rotulo);
  return g;
}

export function criarFaixa(a: AcoesFaixa): Faixa {
  const raiz = document.createElement("div");
  Object.assign(raiz.style, { background: v("faixaBg"), borderBottom: `1px solid ${v("faixaBorda")}`, font: "12px system-ui, sans-serif", color: v("botaoTexto") });
  const abas = document.createElement("div");
  Object.assign(abas.style, { display: "flex", gap: "2px", padding: "2px 8px 0", background: v("faixaAbasBg"), borderBottom: `1px solid ${v("faixaBorda")}` });
  const corpo = document.createElement("div");
  Object.assign(corpo.style, { display: "flex", padding: "4px 4px 2px", minHeight: "78px", overflowX: "auto" });

  const ed = a.edicao;
  const depois = (f: () => void) => () => {
    f();
    ed?.devolverFoco();
  };

  // ---- controles que precisam de estado
  const bCopiar = botao("Copiar", "Copia a seleção (Ctrl+C)", a.copiar, { icone: "copiar", grande: true });
  const bColunas = botao("Ajustar colunas", "Ajusta a largura de todas as colunas ao conteúdo", a.ajustarColunas, { icone: "larguras", grande: true });
  const bLinhas = botao("Ajustar linhas", "Ajusta a altura de todas as linhas ao conteúdo", a.ajustarLinhas, { icone: "alturas", grande: true });
  const bMenos = botao("−", "Diminuir zoom", a.zoomMenos, { texto: "−" });
  const bZoom = botao("100%", "Voltar para 100%", a.zoom100);
  bZoom.style.minWidth = "52px";
  const bMais = botao("+", "Aumentar zoom", a.zoomMais, { texto: "+" });
  const bGrade = botao("Linhas de grade", "Mostra ou esconde as linhas de grade", a.alternarGrade, { icone: "grade", grande: true });
  const bCab = botao("Cabeçalhos", "Mostra ou esconde as letras das colunas e os números das linhas", a.alternarCabecalhos, { icone: "cabecalhos", grande: true });
  const bBarra = botao("Barra de fórmulas", "Mostra ou esconde a barra com o conteúdo da célula", a.alternarBarraDeFormula, { texto: "fx", grande: true });
  const bTema = botao("Tema escuro", "Alterna entre o tema claro e o escuro", a.alternarTema, { icone: "tema", grande: true });
  const bCongelar = botao("Congelar painéis", "Mantém visíveis as linhas acima e as colunas à esquerda da célula selecionada", a.alternarCongelar, { icone: "congelar", grande: true });

  const ctl: Partial<Record<"desfazer" | "refazer" | "n" | "i" | "u" | "t" | "esq" | "cen" | "dir" | "quebra" | "mesclar", HTMLButtonElement>> & { tamanho?: HTMLSelectElement; formato?: HTMLSelectElement; corFonte?: HTMLInputElement; corFundo?: HTMLInputElement } = {};
  const dependemDeSelecao: HTMLButtonElement[] = [];
  const g = (b: HTMLButtonElement): HTMLButtonElement => {
    dependemDeSelecao.push(b);
    return b;
  };

  let inicio: HTMLElement[] = [];
  let dados: HTMLElement[] = [];
  let layout: HTMLElement[] = [];
  if (ed) {
    ctl.desfazer = botao("Desfazer", "Desfaz a última alteração (Ctrl+Z)", depois(ed.desfazer), { icone: "desfazer" });
    ctl.refazer = botao("Refazer", "Refaz o que foi desfeito (Ctrl+Y)", depois(ed.refazer), { icone: "refazer" });
    ctl.n = g(botao("Negrito", "Negrito (Ctrl+B)", depois(() => ed.alternar("negrito")), { texto: "N" }));
    ctl.n.style.fontWeight = "700";
    ctl.i = g(botao("Itálico", "Itálico (Ctrl+I)", depois(() => ed.alternar("italico")), { texto: "I" }));
    ctl.i.style.fontStyle = "italic";
    ctl.u = g(botao("Sublinhado", "Sublinhado (Ctrl+U)", depois(() => ed.alternar("sublinhado")), { texto: "S" }));
    ctl.u.style.textDecoration = "underline";
    ctl.t = g(botao("Tachado", "Tachado", depois(() => ed.alternar("tachado")), { texto: "T" }));
    ctl.t.style.textDecoration = "line-through";
    ctl.tamanho = seletor("Tamanho da fonte", [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36].map((n) => [String(n), String(n)] as [string, string]), (x) => depois(() => ed.tamanho(Number(x)))());
    ctl.corFonte = cor("Cor da fonte", "#000000", (c) => depois(() => ed.corFonte(c))());
    ctl.corFundo = cor("Cor de preenchimento", "#ffffff", (c) => depois(() => ed.corFundo(c))());
    ctl.esq = g(botao("Alinhar à esquerda", "Alinhar à esquerda", depois(() => ed.alinharH("left")), { icone: "esq" }));
    ctl.cen = g(botao("Centralizar", "Centralizar", depois(() => ed.alinharH("center")), { icone: "cen" }));
    ctl.dir = g(botao("Alinhar à direita", "Alinhar à direita", depois(() => ed.alinharH("right")), { icone: "dir" }));
    ctl.quebra = g(botao("Quebrar texto", "Quebra o texto em várias linhas dentro da célula", depois(ed.quebra), { icone: "quebra", grande: true }));
    ctl.mesclar = g(botao("Mesclar", "Une as células selecionadas (ou desfaz a união)", depois(ed.mesclar), { icone: "mesclar", grande: true }));
    ctl.formato = seletor("Formato do número", [...FORMATOS_DA_FAIXA, ["Personalizado", "__outro"]], (x) => {
      if (x !== "__outro") depois(() => ed.formato(x))();
    });
    const bordas = seletor("Bordas", [["Bordas…", ""], ["Todas as bordas", "todas"], ["Contorno", "contorno"], ["Sem bordas", "nenhuma"]], (x) => {
      if (x) depois(() => ed.bordas(x as "todas" | "contorno" | "nenhuma"))();
      bordas.value = "";
    });
    const salvar = botao("Salvar .xlsx", "Baixa a planilha como arquivo do Excel (Ctrl+S)", depois(ed.salvar), { icone: "salvar", grande: true });
    const mais = (rotulo: string, titulo: string, ic: string, acao: () => void): HTMLButtonElement => g(botao(rotulo, titulo, depois(acao), { icone: ic, grande: true }));
    const peq = (rotulo: string, titulo: string, ic: string, acao: () => void): HTMLButtonElement => g(botao(rotulo, titulo, depois(acao), { icone: ic }));

    inicio = [
      grupo("Arquivo", salvar),
      grupo("Desfazer", coluna(ctl.desfazer, ctl.refazer)),
      grupo("Área de transferência", bCopiar),
      grupo("Fonte", coluna(linha(ctl.tamanho, ctl.n, ctl.i, ctl.u, ctl.t), linha(ctl.corFonte, ctl.corFundo, bordas))),
      grupo("Alinhamento", coluna(linha(ctl.esq, ctl.cen, ctl.dir)), ctl.quebra, ctl.mesclar),
      grupo("Número", coluna(ctl.formato)),
      grupo("Células",
        mais("Inserir linha", "Insere linha acima da seleção", "maisLinha", () => ed.estrutura("inserirLinha")),
        mais("Excluir linha", "Exclui as linhas da seleção", "menosLinha", () => ed.estrutura("excluirLinha")),
        mais("Inserir coluna", "Insere coluna à esquerda da seleção", "maisColuna", () => ed.estrutura("inserirColuna")),
        mais("Excluir coluna", "Exclui as colunas da seleção", "menosColuna", () => ed.estrutura("excluirColuna"))),
      grupo("Edição",
        mais("Limpar", "Apaga o conteúdo da seleção (Delete)", "limpar", ed.limpar),
        coluna(peq("Preencher para baixo", "Repete a primeira linha da seleção nas outras (Ctrl+D)", "baixo", () => ed.preencher("baixo")), peq("Preencher à direita", "Repete a primeira coluna da seleção nas outras (Ctrl+R)", "direita", () => ed.preencher("direita")))),
    ];
    dados = [
      grupo("Classificar e filtrar",
        mais("Classificar A→Z", "Ordena as linhas da seleção pela coluna da célula ativa, do menor para o maior", "az", () => ed.ordenar(true)),
        mais("Classificar Z→A", "Ordena as linhas da seleção pela coluna da célula ativa, do maior para o menor", "za", () => ed.ordenar(false))),
      grupo("Preencher",
        mais("Para baixo", "Repete a primeira linha da seleção nas outras (Ctrl+D)", "baixo", () => ed.preencher("baixo")),
        mais("À direita", "Repete a primeira coluna da seleção nas outras (Ctrl+R)", "direita", () => ed.preencher("direita"))),
    ];
    layout = [
      grupo("Linhas e colunas",
        mais("Ocultar linhas", "Esconde as linhas da seleção", "ocultar", () => ed.ocultar("linhas", true)),
        mais("Reexibir linhas", "Mostra as linhas ocultas ao redor da seleção", "reexibir", () => ed.ocultar("linhas", false)),
        mais("Ocultar colunas", "Esconde as colunas da seleção", "ocultar", () => ed.ocultar("colunas", true)),
        mais("Reexibir colunas", "Mostra as colunas ocultas ao redor da seleção", "reexibir", () => ed.ocultar("colunas", false))),
    ];
  } else inicio = [grupo("Área de transferência", bCopiar)];

  layout = [grupo("Janela", bCongelar), grupo("Tamanho", bColunas, bLinhas), ...layout];
  const exibir = [grupo("Zoom", linha(bMenos, bZoom, bMais)), grupo("Mostrar", bGrade, bCab, bBarra), grupo("Aparência", bTema)];

  const nomes = ["Início", ...(ed ? ["Dados"] : []), "Layout", "Exibir"];
  const paineis = [inicio, ...(ed ? [dados] : []), layout, exibir];
  const botoesAba = nomes.map((nome, i) => {
    const b = document.createElement("button");
    b.type = "button";
    b.textContent = nome;
    Object.assign(b.style, { border: "none", background: "transparent", padding: "5px 14px", font: "inherit", cursor: "pointer", borderBottom: "2px solid transparent" });
    b.addEventListener("click", () => mostrar(i));
    return b;
  });
  function mostrar(i: number): void {
    botoesAba.forEach((b, k) => {
      b.style.color = k === i ? v("selecao") : v("abaTexto");
      b.style.fontWeight = k === i ? "600" : "400";
      b.style.borderBottom = k === i ? `2px solid ${v("selecao")}` : "2px solid transparent";
    });
    corpo.replaceChildren(...paineis[i]!);
  }
  abas.append(...botoesAba);
  raiz.append(abas, corpo);
  mostrar(0);

  const marcar = (b: HTMLButtonElement, ligado: boolean): void => {
    b.dataset.ativo = ligado ? "1" : "0";
    b.style.background = ligado ? v("marcado") : "transparent";
    b.style.borderColor = ligado ? v("marcadoBorda") : "transparent";
  };
  const habilitar = (b: HTMLButtonElement | undefined, ok: boolean): void => {
    if (!b) return;
    b.disabled = !ok;
    b.style.opacity = ok ? "1" : "0.45";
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
        marcar(ctl.n!, x.negrito);
        marcar(ctl.i!, x.italico);
        marcar(ctl.u!, x.sublinhado);
        marcar(ctl.t!, x.tachado);
        marcar(ctl.esq!, x.alinhamentoH === "left");
        marcar(ctl.cen!, x.alinhamentoH === "center");
        marcar(ctl.dir!, x.alinhamentoH === "right");
        marcar(ctl.quebra!, x.quebra);
        marcar(ctl.mesclar!, x.mesclada);
        if (!Array.from(ctl.tamanho!.options).some((o) => o.value === String(x.tamanho))) ctl.tamanho!.append(new Option(String(x.tamanho), String(x.tamanho)));
        ctl.tamanho!.value = String(x.tamanho);
        ctl.formato!.value = FORMATOS_DA_FAIXA.some(([, c]) => c === x.formato) ? x.formato : "__outro";
        ctl.corFonte!.value = /^#[0-9a-f]{6}$/i.test(x.corFonte) ? x.corFonte.toLowerCase() : "#000000";
        ctl.corFundo!.value = /^#[0-9a-f]{6}$/i.test(x.corFundo) ? x.corFundo.toLowerCase() : "#ffffff";
      }
    },
  };
}
