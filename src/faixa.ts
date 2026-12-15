import { v } from "./tema";

/** Faixa de opções (como a do Excel) para o visualizador: abas Início e Exibir. Só monta DOM e chama as ações. */

/** Ações de edição: só existem quando o visualizador é aberto com `editavel: true`. */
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

function botao(rotulo: string, titulo: string, aoClicar: () => void, opcoes: { marcavel?: boolean } = {}): HTMLButtonElement {
  const b = document.createElement("button");
  b.type = "button";
  b.textContent = rotulo;
  b.title = titulo;
  Object.assign(b.style, {
    border: "1px solid transparent", background: "transparent", borderRadius: "3px", padding: "5px 9px", font: "inherit",
    color: v("botaoTexto"), cursor: "pointer", whiteSpace: "nowrap",
  });
  b.addEventListener("mouseenter", () => { if (!b.disabled) b.style.background = v("hover"); });
  b.addEventListener("mouseleave", () => { b.style.background = b.dataset.ativo === "1" ? v("marcado") : "transparent"; });
  b.addEventListener("click", aoClicar);
  if (opcoes.marcavel) b.dataset.marcavel = "1";
  return b;
}

function seletor(titulo: string, opcoes: Array<[string, string]>, aoMudar: (valor: string) => void): HTMLSelectElement {
  const s = document.createElement("select");
  s.title = titulo;
  Object.assign(s.style, { border: `1px solid ${v("borda")}`, background: v("fundo"), color: v("botaoTexto"), borderRadius: "3px", padding: "4px", font: "inherit", maxWidth: "150px" });
  for (const [rotulo, valor] of opcoes) s.append(new Option(rotulo, valor));
  s.addEventListener("change", () => aoMudar(s.value));
  return s;
}

function cor(titulo: string, inicial: string, aoMudar: (valor: string) => void): HTMLInputElement {
  const i = document.createElement("input");
  i.type = "color";
  i.title = titulo;
  i.value = inicial;
  Object.assign(i.style, { width: "30px", height: "26px", padding: "0", border: `1px solid ${v("borda")}`, background: "transparent", cursor: "pointer" });
  i.addEventListener("change", () => aoMudar(i.value));
  return i;
}

function grupo(titulo: string, ...itens: HTMLElement[]): HTMLElement {
  const g = document.createElement("div");
  Object.assign(g.style, { display: "flex", flexDirection: "column", borderRight: `1px solid ${v("borda")}`, padding: "0 8px", justifyContent: "space-between" });
  const linha = document.createElement("div");
  Object.assign(linha.style, { display: "flex", gap: "2px", alignItems: "center", flex: "1" });
  linha.append(...itens);
  const rotulo = document.createElement("div");
  Object.assign(rotulo.style, { fontSize: "11px", color: v("rotulo"), textAlign: "center", paddingBottom: "2px" });
  rotulo.textContent = titulo;
  g.append(linha, rotulo);
  return g;
}

export function criarFaixa(a: AcoesFaixa): Faixa {
  const raiz = document.createElement("div");
  Object.assign(raiz.style, { background: v("faixaBg"), borderBottom: `1px solid ${v("faixaBorda")}`, font: "12px system-ui, sans-serif", color: v("botaoTexto") });

  const abas = document.createElement("div");
  Object.assign(abas.style, { display: "flex", gap: "2px", padding: "2px 8px 0", background: v("faixaAbasBg"), borderBottom: `1px solid ${v("faixaBorda")}` });
  const corpo = document.createElement("div");
  Object.assign(corpo.style, { display: "flex", padding: "4px 4px 2px", minHeight: "58px", overflowX: "auto" });

  const bCopiar = botao("Copiar", "Copia o conteúdo da célula selecionada", a.copiar);
  const bColunas = botao("Ajustar colunas", "Ajusta a largura de todas as colunas ao conteúdo", a.ajustarColunas);
  const bLinhas = botao("Ajustar linhas", "Ajusta a altura de todas as linhas ao conteúdo", a.ajustarLinhas);
  const bMenos = botao("−", "Diminuir zoom", a.zoomMenos);
  const bZoom = botao("100%", "Voltar para 100%", a.zoom100);
  bZoom.style.minWidth = "52px";
  const bMais = botao("+", "Aumentar zoom", a.zoomMais);
  const bGrade = botao("Linhas de grade", "Mostra ou esconde as linhas de grade", a.alternarGrade, { marcavel: true });
  const bCab = botao("Cabeçalhos", "Mostra ou esconde as letras das colunas e os números das linhas", a.alternarCabecalhos, { marcavel: true });
  const bBarra = botao("Barra de fórmulas", "Mostra ou esconde a barra com o conteúdo da célula", a.alternarBarraDeFormula, { marcavel: true });
  const bTema = botao("Tema escuro", "Alterna entre o tema claro e o escuro", a.alternarTema, { marcavel: true });
  const bCongelar = botao("Congelar painéis", "Mantém visíveis as linhas acima e as colunas à esquerda da célula selecionada", a.alternarCongelar);

  const ed = a.edicao;
  const ctl: {
    salvar?: HTMLButtonElement; desfazer?: HTMLButtonElement; refazer?: HTMLButtonElement;
    n?: HTMLButtonElement; i?: HTMLButtonElement; u?: HTMLButtonElement; t?: HTMLButtonElement;
    tamanho?: HTMLSelectElement; corFonte?: HTMLInputElement; corFundo?: HTMLInputElement;
    quebra?: HTMLButtonElement; mesclar?: HTMLButtonElement; formato?: HTMLSelectElement;
    esq?: HTMLButtonElement; cen?: HTMLButtonElement; dir?: HTMLButtonElement;
  } = {};
  const gruposEdicao: HTMLElement[] = [];
  let gruposFormatar: HTMLElement[] = [];
  const depois = (f: () => void) => () => {
    f();
    ed?.devolverFoco();
  };
  if (ed) {
    ctl.salvar = botao("Salvar .xlsx", "Baixa a planilha como arquivo do Excel (Ctrl+S)", depois(ed.salvar));
    ctl.desfazer = botao("Desfazer", "Desfaz a última alteração (Ctrl+Z)", depois(ed.desfazer));
    ctl.refazer = botao("Refazer", "Refaz o que foi desfeito (Ctrl+Y)", depois(ed.refazer));
    ctl.n = botao("N", "Negrito (Ctrl+B)", depois(() => ed.alternar("negrito")), { marcavel: true });
    ctl.n.style.fontWeight = "700";
    ctl.i = botao("I", "Itálico (Ctrl+I)", depois(() => ed.alternar("italico")), { marcavel: true });
    ctl.i.style.fontStyle = "italic";
    ctl.u = botao("S", "Sublinhado (Ctrl+U)", depois(() => ed.alternar("sublinhado")), { marcavel: true });
    ctl.u.style.textDecoration = "underline";
    ctl.t = botao("T", "Tachado", depois(() => ed.alternar("tachado")), { marcavel: true });
    ctl.t.style.textDecoration = "line-through";
    ctl.tamanho = seletor("Tamanho da fonte", [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36].map((n) => [String(n), String(n)] as [string, string]), (x) => depois(() => ed.tamanho(Number(x)))());
    ctl.corFonte = cor("Cor da fonte", "#000000", (c) => depois(() => ed.corFonte(c))());
    ctl.corFundo = cor("Cor de preenchimento", "#ffffff", (c) => depois(() => ed.corFundo(c))());
    ctl.esq = botao("⇤", "Alinhar à esquerda", depois(() => ed.alinharH("left")), { marcavel: true });
    ctl.cen = botao("↔", "Centralizar", depois(() => ed.alinharH("center")), { marcavel: true });
    ctl.dir = botao("⇥", "Alinhar à direita", depois(() => ed.alinharH("right")), { marcavel: true });
    ctl.quebra = botao("Quebrar texto", "Quebra o texto em várias linhas dentro da célula", depois(ed.quebra), { marcavel: true });
    ctl.mesclar = botao("Mesclar", "Une as células selecionadas (ou desfaz a união)", depois(ed.mesclar), { marcavel: true });
    ctl.formato = seletor("Formato do número", [...FORMATOS_DA_FAIXA, ["Personalizado", "__outro"]], (x) => {
      if (x !== "__outro") depois(() => ed.formato(x))();
    });
    const bordas = seletor("Bordas", [["Bordas…", ""], ["Todas as bordas", "todas"], ["Contorno", "contorno"], ["Sem bordas", "nenhuma"]], (x) => {
      if (x) depois(() => ed.bordas(x as "todas" | "contorno" | "nenhuma"))();
      bordas.value = "";
    });
    gruposEdicao.push(
      grupo("Arquivo", ctl.salvar),
      grupo("Histórico", ctl.desfazer, ctl.refazer),
    );
    gruposFormatar = [
      grupo("Fonte", ctl.n, ctl.i, ctl.u, ctl.t, ctl.tamanho, ctl.corFonte, ctl.corFundo),
      grupo("Alinhamento", ctl.esq, ctl.cen, ctl.dir, ctl.quebra, ctl.mesclar),
      grupo("Número", ctl.formato),
      grupo("Bordas", bordas),
      grupo("Células", botao("+ Linha", "Insere linha acima da seleção", depois(() => ed.estrutura("inserirLinha"))), botao("− Linha", "Exclui as linhas da seleção", depois(() => ed.estrutura("excluirLinha"))), botao("+ Coluna", "Insere coluna à esquerda da seleção", depois(() => ed.estrutura("inserirColuna"))), botao("− Coluna", "Exclui as colunas da seleção", depois(() => ed.estrutura("excluirColuna"))), botao("Limpar", "Apaga o conteúdo da seleção (Delete)", depois(ed.limpar))),
    ];
  }
  const painelInicio = [...gruposEdicao, grupo("Área de transferência", bCopiar), ...gruposFormatar, grupo(ed ? "Tamanho" : "Células", bColunas, bLinhas)];
  const painelExibir = [grupo("Zoom", bMenos, bZoom, bMais), grupo("Mostrar", bGrade, bCab, bBarra), grupo("Janela", bCongelar), grupo("Aparência", bTema)];

  const nomes = ["Início", "Exibir"];
  const paineis = [painelInicio, painelExibir];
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
  return {
    el: raiz,
    atualizar(e) {
      bZoom.textContent = `${Math.round(e.zoom * 100)}%`;
      marcar(bGrade, e.grade);
      marcar(bCab, e.cabecalhos);
      marcar(bBarra, e.barraDeFormula);
      marcar(bTema, e.escuro);
      bCongelar.textContent = e.congelado ? "Descongelar painéis" : "Congelar painéis";
      bCongelar.disabled = !e.congelado && !e.temSelecao;
      bCongelar.style.opacity = bCongelar.disabled ? "0.45" : "1";
      bCopiar.disabled = !e.temSelecao;
      bCopiar.style.opacity = bCopiar.disabled ? "0.45" : "1";
      const x = e.edicao;
      if (x && ed) {
        const hab = (b: HTMLButtonElement | undefined, ok: boolean): void => {
          if (!b) return;
          b.disabled = !ok;
          b.style.opacity = ok ? "1" : "0.45";
        };
        hab(ctl.desfazer, x.podeDesfazer);
        hab(ctl.refazer, x.podeRefazer);
        marcar(ctl.n!, x.negrito);
        marcar(ctl.i!, x.italico);
        marcar(ctl.u!, x.sublinhado);
        marcar(ctl.t!, x.tachado);
        marcar(ctl.esq!, x.alinhamentoH === "left");
        marcar(ctl.cen!, x.alinhamentoH === "center");
        marcar(ctl.dir!, x.alinhamentoH === "right");
        marcar(ctl.quebra!, x.quebra);
        marcar(ctl.mesclar!, x.mesclada);
        ctl.tamanho!.value = String(x.tamanho);
        if (!Array.from(ctl.tamanho!.options).some((o) => o.value === String(x.tamanho))) ctl.tamanho!.append(new Option(String(x.tamanho), String(x.tamanho)));
        ctl.tamanho!.value = String(x.tamanho);
        ctl.formato!.value = FORMATOS_DA_FAIXA.some(([, c]) => c === x.formato) ? x.formato : "__outro";
        ctl.corFonte!.value = /^#[0-9a-f]{6}$/i.test(x.corFonte) ? x.corFonte.toLowerCase() : "#000000";
        ctl.corFundo!.value = /^#[0-9a-f]{6}$/i.test(x.corFundo) ? x.corFundo.toLowerCase() : "#ffffff";
        for (const b of [ctl.n, ctl.i, ctl.u, ctl.t, ctl.esq, ctl.cen, ctl.dir, ctl.quebra, ctl.mesclar]) if (b) b.disabled = !e.temSelecao;
      }
    },
  };
}
