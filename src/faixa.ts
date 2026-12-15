import { v } from "./tema";

/** Faixa de opções (como a do Excel) para o visualizador: abas Início e Exibir. Só monta DOM e chama as ações. */

export interface AcoesFaixa {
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

  const painelInicio = [grupo("Área de transferência", bCopiar), grupo("Células", bColunas, bLinhas)];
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
    },
  };
}
