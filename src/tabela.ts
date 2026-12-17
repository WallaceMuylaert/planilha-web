import type { Aba, EstiloCondicional, Intervalo, Planilha, Tabela } from "./model";
import { chave } from "./model";
import { attr, els, primeiro } from "./xml";

/** Tabelas do Excel: leitura e gravação (xl/tables/tableN.xml) e a aparência dos estilos prontos. */

const escaparXml = (t: string): string => t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const bool = (v: string | null, padrao: boolean): boolean => (v === null ? padrao : v === "1" || v === "true");

/** Cores de destaque do tema padrão do Office (usadas se o arquivo não trouxer tema). */
export const DESTAQUES_PADRAO = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47"];

export interface TabelaLida {
  tabela: Tabela;
  /** Filtro que vinha no cabeçalho (coluna relativa → valores visíveis). */
  filtro: Map<number, Set<string>> | null;
}

export function lerTabela(xml: string, lerIntervalo: (ref: string) => Intervalo): TabelaLida | null {
  const t = primeiro(xml, "table");
  const ref = attr(t, "ref");
  if (!t || !ref) return null;
  const info = primeiro(t.miolo, "tableStyleInfo");
  const colunas = els(primeiro(t.miolo, "tableColumns")?.miolo ?? "", "tableColumn");
  const totais = Number(attr(t, "totalsRowCount") ?? 0) > 0;
  const tabela: Tabela = {
    nome: attr(t, "displayName") ?? attr(t, "name") ?? "Tabela1",
    intervalo: lerIntervalo(ref),
    estilo: attr(info, "name"),
    cabecalho: attr(t, "headerRowCount") !== "0",
    totais,
    linhasZebradas: bool(attr(info, "showRowStripes"), true),
    colunasZebradas: bool(attr(info, "showColumnStripes"), false),
    primeiraColuna: bool(attr(info, "showFirstColumn"), false),
    ultimaColuna: bool(attr(info, "showLastColumn"), false),
  };
  if (totais) {
    tabela.totaisColunas = colunas.map((c) => {
      const f = attr(c, "totalsRowFunction");
      const r = attr(c, "totalsRowLabel");
      return { ...(f && f !== "none" ? { funcao: f } : {}), ...(r ? { rotulo: r } : {}) };
    });
  }
  let filtro: Map<number, Set<string>> | null = null;
  const auto = primeiro(t.miolo, "autoFilter");
  if (auto && tabela.cabecalho) {
    filtro = new Map();
    for (const fc of els(auto.miolo, "filterColumn")) {
      const lista = primeiro(fc.miolo, "filters");
      if (!lista) continue;
      const valores = new Set(els(lista.miolo, "filter").map((f) => attr(f, "val") ?? ""));
      if (attr(lista, "blank") === "1") valores.add("");
      filtro.set(Number(attr(fc, "colId") ?? 0), valores);
    }
  }
  return { tabela, filtro };
}

/** Nomes das colunas: o texto do cabeçalho, sem repetir (o Excel exige), ou "ColunaN". */
export function nomesDasColunas(aba: Aba, t: Tabela): string[] {
  const usados = new Set<string>();
  const nomes: string[] = [];
  for (let c = t.intervalo.c1; c <= t.intervalo.c2; c++) {
    const base = (t.cabecalho ? aba.celulas.get(chave(t.intervalo.l1, c))?.texto.trim() : "") || `Coluna${c - t.intervalo.c1 + 1}`;
    let nome = base;
    for (let n = 2; usados.has(nome.toLowerCase()); n++) nome = `${base}${n}`;
    usados.add(nome.toLowerCase());
    nomes.push(nome);
  }
  return nomes;
}

export function xmlTabela(aba: Aba, t: Tabela, id: number, ref: (i: Intervalo) => string): string {
  const nomes = nomesDasColunas(aba, t);
  const i = t.intervalo;
  let filtro = "";
  if (t.cabecalho) {
    const area = { ...i, l2: t.totais ? i.l2 - 1 : i.l2 };
    const f = aba.filtro?.tabela === t.nome ? aba.filtro : undefined;
    const colunas = f ? [...f.colunas].map(([c, valores]) => `<filterColumn colId="${c - i.c1}"><filters${valores.has("") ? ' blank="1"' : ""}>${[...valores].filter((v) => v !== "").map((v) => `<filter val="${escaparXml(v)}"/>`).join("")}</filters></filterColumn>`).join("") : "";
    filtro = `<autoFilter ref="${ref(area)}">${colunas}</autoFilter>`;
  }
  const cols = nomes.map((n, k) => {
    const tot = t.totais ? t.totaisColunas?.[k] : undefined;
    const extra = (tot?.funcao ? ` totalsRowFunction="${tot.funcao}"` : "") + (tot?.rotulo ? ` totalsRowLabel="${escaparXml(tot.rotulo)}"` : "");
    return `<tableColumn id="${k + 1}" name="${escaparXml(n)}"${extra}/>`;
  });
  const estilo = t.estilo ? `<tableStyleInfo name="${escaparXml(t.estilo)}" showFirstColumn="${+t.primeiraColuna}" showLastColumn="${+t.ultimaColuna}" showRowStripes="${+t.linhasZebradas}" showColumnStripes="${+t.colunasZebradas}"/>` : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${id}" name="${escaparXml(t.nome)}" displayName="${escaparXml(t.nome)}" ref="${ref(i)}"${t.cabecalho ? "" : ' headerRowCount="0"'}${t.totais ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}>${filtro}<tableColumns count="${cols.length}">${cols.join("")}</tableColumns>${estilo}</table>`;
}

// ---- aparência dos estilos prontos (TableStyleLight1..21, Medium1..28, Dark1..11)

const hex = (c: string): [number, number, number] => {
  const h = c.replace("#", "");
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
};
const paraHex = (r: number, g: number, b: number): string => `#${[r, g, b].map((x) => Math.round(Math.max(0, Math.min(255, x))).toString(16).padStart(2, "0")).join("").toUpperCase()}`;
/** Mistura com branco (f = quanto de branco: 0,8 = bem clarinho). */
export const clarear = (c: string, f: number): string => paraHex(...(hex(c).map((x) => x + (255 - x) * f) as [number, number, number]));
const escurecer = (c: string, f: number): string => paraHex(...(hex(c).map((x) => x * (1 - f)) as [number, number, number]));

export interface Aparencia {
  cabecalho: EstiloCondicional;
  faixa1: EstiloCondicional;
  faixa2: EstiloCondicional;
  totais: EstiloCondicional;
  destaque: EstiloCondicional; // primeira/última coluna
  /** Linhas entre as linhas do corpo (null = sem). */
  linha: string | null;
  /** Contorno da tabela (null = sem). */
  contorno: string | null;
}

/** Aproximação dos estilos prontos do Excel: família (claro, médio, escuro) e cor de destaque. */
export function aparenciaDoEstilo(nome: string | null, tema?: string[]): Aparencia | null {
  const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(nome ?? "");
  if (!m) return null;
  const familia = m[1]!;
  const n = Number(m[2]);
  const destaques = tema && tema.length >= 10 ? tema.slice(4, 10) : DESTAQUES_PADRAO;
  const k = (n - 1) % 7;
  const grupo = Math.floor((n - 1) / 7);
  const cor = k === 0 ? (familia === "Dark" ? "#404040" : "#000000") : destaques[k - 1]!;
  const fino = (c: string) => ({ estilo: "thin", cor: c });
  const branco = { cor: "#FFFFFF", negrito: true };
  if (familia === "Light") {
    if (grupo === 1)
      return { cabecalho: { fundo: cor, ...branco }, faixa1: {}, faixa2: {}, totais: { negrito: true, bordas: { cima: { estilo: "double", cor } } }, destaque: { negrito: true }, linha: cor, contorno: cor };
    return {
      cabecalho: { negrito: true, bordas: { baixo: fino(cor) } },
      faixa1: { fundo: clarear(cor === "#000000" ? "#808080" : cor, k === 0 ? 0.7 : 0.8) },
      faixa2: {},
      totais: { negrito: true, bordas: { cima: { estilo: "double", cor } } },
      destaque: { negrito: true },
      linha: grupo === 2 ? cor : null,
      contorno: cor,
    };
  }
  if (familia === "Medium") {
    const claro = clarear(cor === "#000000" ? "#808080" : cor, 0.8);
    const medio = clarear(cor === "#000000" ? "#808080" : cor, 0.6);
    if (grupo === 1) return { cabecalho: { fundo: "#000000", ...branco }, faixa1: { fundo: medio }, faixa2: { fundo: claro }, totais: { negrito: true, fundo: claro, bordas: { cima: { estilo: "double", cor: "#000000" } } }, destaque: { negrito: true }, linha: "#FFFFFF", contorno: null };
    if (grupo === 3) return { cabecalho: { negrito: true, fundo: medio }, faixa1: { fundo: medio }, faixa2: { fundo: claro }, totais: { negrito: true, bordas: { cima: { estilo: "double", cor } } }, destaque: { negrito: true }, linha: cor, contorno: cor };
    return {
      cabecalho: { fundo: cor, ...branco },
      faixa1: { fundo: claro },
      faixa2: {},
      totais: { negrito: true, bordas: { cima: { estilo: "double", cor } } },
      destaque: { negrito: true },
      linha: grupo === 2 ? "#000000" : medio,
      contorno: grupo === 2 ? "#000000" : medio,
    };
  }
  // Dark
  if (grupo === 0) return { cabecalho: { fundo: "#000000", ...branco }, faixa1: { fundo: escurecer(cor, 0.25), cor: "#FFFFFF" }, faixa2: { fundo: cor, cor: "#FFFFFF" }, totais: { fundo: escurecer(cor, 0.5), ...branco }, destaque: { negrito: true }, linha: null, contorno: null };
  return { cabecalho: { fundo: escurecer(cor, 0.5), ...branco }, faixa1: { fundo: clarear(cor, 0.6) }, faixa2: { fundo: clarear(cor, 0.8) }, totais: { negrito: true, bordas: { cima: { estilo: "double", cor: "#000000" } } }, destaque: { negrito: true }, linha: null, contorno: null };
}

/** Aparência da célula (l, c) por estar numa tabela, ou null. */
export function efeitoDaTabela(t: Tabela, l: number, c: number, tema?: string[]): EstiloCondicional | null {
  const i = t.intervalo;
  if (l < i.l1 || l > i.l2 || c < i.c1 || c > i.c2) return null;
  const a = aparenciaDoEstilo(t.estilo, tema);
  if (!a) return null;
  const ehCab = t.cabecalho && l === i.l1;
  const ehTot = t.totais && l === i.l2;
  const ini = t.cabecalho ? i.l1 + 1 : i.l1;
  let e: EstiloCondicional;
  if (ehCab) e = { ...a.cabecalho };
  else if (ehTot) e = { ...a.totais };
  else {
    const faixaL = t.linhasZebradas ? (l - ini) % 2 === 0 : false;
    const faixaC = t.colunasZebradas ? (c - i.c1) % 2 === 0 : false;
    e = { ...(faixaL || faixaC ? a.faixa1 : a.faixa2) };
    if ((t.primeiraColuna && c === i.c1) || (t.ultimaColuna && c === i.c2)) e = { ...e, ...a.destaque };
  }
  const bordas = { ...e.bordas };
  const fino = (cor: string) => ({ estilo: "thin", cor });
  if (a.linha && !ehCab && l < i.l2 && !(t.totais && l === i.l2 - 1)) bordas.baixo ??= fino(a.linha);
  if (a.contorno) {
    if (l === i.l1) bordas.cima ??= fino(a.contorno);
    if (l === i.l2) bordas.baixo ??= fino(a.contorno);
    if (c === i.c1 && a.linha === a.contorno && /Light(8|9|1[0-4])$|Light(1[5-9]|2[01])$/.test(t.estilo ?? "")) bordas.esq ??= fino(a.contorno);
    if (c === i.c2 && a.linha === a.contorno && /Light(8|9|1[0-4])$|Light(1[5-9]|2[01])$/.test(t.estilo ?? "")) bordas.dir ??= fino(a.contorno);
  }
  if (Object.keys(bordas).length) e.bordas = bordas;
  return e;
}

export const tabelaEm = (aba: Aba | undefined, l: number, c: number): Tabela | null =>
  aba?.tabelas?.find((t) => l >= t.intervalo.l1 && l <= t.intervalo.l2 && c >= t.intervalo.c1 && c <= t.intervalo.c2) ?? null;

/** Próximo nome livre: Tabela1, Tabela2... (único no arquivo todo, como o Excel exige). */
export function nomeDeTabelaLivre(p: Planilha, base = "Tabela"): string {
  const usados = new Set(p.abas.flatMap((a) => a.tabelas ?? []).map((t) => t.nome.toLowerCase()));
  let n = 1;
  while (usados.has(`${base}${n}`.toLowerCase())) n++;
  return `${base}${n}`;
}

/** Estilos oferecidos no botão "Formatar como tabela". */
export const ESTILOS_DE_TABELA: Array<[string, string]> = [
  ["TableStyleMedium2", "Azul"],
  ["TableStyleMedium3", "Laranja"],
  ["TableStyleMedium4", "Cinza"],
  ["TableStyleMedium5", "Amarelo"],
  ["TableStyleMedium6", "Azul-claro"],
  ["TableStyleMedium7", "Verde"],
  ["TableStyleMedium1", "Preto e branco"],
  ["TableStyleLight9", "Azul claro (só cabeçalho)"],
  ["TableStyleLight1", "Discreto"],
  ["TableStyleDark2", "Escuro azul"],
];
