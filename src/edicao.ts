import { chave, type Aba, type Borda, type Celula, type Estilo, type Intervalo, type Planilha, type Valor } from "./model";
import { formatarValor, PT_BR, type Regiao } from "./numfmt";

/** Operações de edição sobre o modelo. Tudo aqui é lógica pura (sem tela), para poder ser testada. */

// ---------------------------------------------------------------- texto digitado -> valor

export interface Interpretado {
  valor: Valor;
  /** Formato sugerido pelo que foi digitado (data, porcentagem). Só vale se a célula está em "Geral". */
  formato?: string;
  /** Digitou algo que começa com "=". */
  formula?: string;
}

function escaparRegex(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/** Número de série do Excel para uma data (sistema 1900, como o Excel). */
export function serialDeData(ano: number, mes: number, dia: number): number | null {
  const d = new Date(Date.UTC(ano, mes - 1, dia));
  if (d.getUTCFullYear() !== ano || d.getUTCMonth() !== mes - 1 || d.getUTCDate() !== dia) return null;
  const dias = Math.round(d.getTime() / 86_400_000) + 25569;
  return dias >= 61 ? dias : dias - 1;
}

/** Interpreta o texto digitado como o Excel faz: número, porcentagem, data, verdadeiro/falso, fórmula ou texto. */
export function interpretar(texto: string, regiao: Regiao = PT_BR): Interpretado {
  const t = texto.trim();
  if (t === "") return { valor: null };
  if (t.startsWith("=") && t.length > 1) return { valor: null, formula: t.slice(1) };
  if (/^(true|verdadeiro)$/i.test(t)) return { valor: true };
  if (/^(false|falso)$/i.test(t)) return { valor: false };

  const dec = escaparRegex(regiao.decimal);
  const mil = escaparRegex(regiao.milhar);
  const numero = new RegExp(`^([+-]?)(\\d{1,3}(?:${mil}\\d{3})+|\\d+)(?:${dec}(\\d+))?(%?)$`);
  const m = numero.exec(t);
  if (m) {
    const inteiro = m[2]!.split(regiao.milhar).join("");
    let n = Number(`${inteiro}${m[3] ? `.${m[3]}` : ""}`);
    if (m[1] === "-") n = -n;
    if (m[4] === "%") return { valor: n / 100, formato: m[3] ? "0.00%" : "0%" };
    return { valor: n };
  }
  const nc = /^([+-]?)(\d+)?(?:[.,](\d+))?[eE]([+-]?\d+)$/.exec(t);
  if (nc && (nc[2] || nc[3])) return { valor: Number(t.replace(",", ".")) };

  const data = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t);
  if (data) {
    const [d, mes] = regiao.decimal === "," ? [Number(data[1]), Number(data[2])] : [Number(data[2]), Number(data[1])];
    const serial = serialDeData(Number(data[3]), mes, d);
    if (serial !== null) return { valor: serial, formato: regiao.decimal === "," ? "dd/mm/yyyy" : "mm/dd/yyyy" };
  }
  return { valor: t };
}

// ---------------------------------------------------------------- estilos

export type AjusteEstilo = Partial<Omit<Estilo, "bordas">> & { bordas?: Estilo["bordas"] };

/** Devolve o índice do estilo igual ao de `base` com o ajuste aplicado (reaproveita um igual, se já existir). */
export function estiloDerivado(planilha: Planilha, base: number, ajuste: AjusteEstilo): number {
  const atual = planilha.estilos[base] ?? planilha.estilos[0]!;
  const novo: Estilo = { ...atual, ...ajuste, bordas: ajuste.bordas ? { ...ajuste.bordas } : { ...atual.bordas } };
  if (ajuste.cor !== undefined && ajuste.corAutomatica === undefined) novo.corAutomatica = false;
  const alvo = JSON.stringify(novo);
  const i = planilha.estilos.findIndex((e) => JSON.stringify(e) === alvo);
  if (i >= 0) return i;
  planilha.estilos.push(novo);
  return planilha.estilos.length - 1;
}

// ---------------------------------------------------------------- mudanças de célula

export interface Mudanca {
  aba: Aba;
  chave: string;
  antes: Celula | undefined;
  depois: Celula | undefined;
}

export interface Comando {
  rotulo: string;
  fazer(): void;
  desfazer(): void;
}

function recontar(aba: Aba): void {
  let l = 0;
  let c = 0;
  for (const k of aba.celulas.keys()) {
    const [kl, kc] = k.split(",").map(Number) as [number, number];
    if (kl + 1 > l) l = kl + 1;
    if (kc + 1 > c) c = kc + 1;
  }
  for (const m of aba.mesclagens) {
    if (m.l2 + 1 > l) l = m.l2 + 1;
    if (m.c2 + 1 > c) c = m.c2 + 1;
  }
  aba.linhas = Math.max(aba.linhas, l);
  aba.colunas = Math.max(aba.colunas, c);
}

function gravar(m: Mudanca, cel: Celula | undefined): void {
  if (cel) m.aba.celulas.set(m.chave, cel);
  else m.aba.celulas.delete(m.chave);
}

/** Comando que aplica (e desfaz) um lote de mudanças de célula. */
export function comandoCelulas(rotulo: string, mudancas: Mudanca[]): Comando {
  return {
    rotulo,
    fazer() {
      for (const m of mudancas) gravar(m, m.depois);
      for (const m of mudancas) recontar(m.aba);
    },
    desfazer() {
      for (const m of [...mudancas].reverse()) gravar(m, m.antes);
    },
  };
}

function mudanca(aba: Aba, l: number, c: number, depois: Celula | undefined): Mudanca {
  const k = chave(l, c);
  return { aba, chave: k, antes: aba.celulas.get(k), depois };
}

/** Escreve o que a pessoa digitou numa célula. Mantém o estilo; sugere data/% só se estava em "Geral". */
export function mudancaTexto(planilha: Planilha, aba: Aba, l: number, c: number, texto: string, regiao: Regiao = PT_BR): Mudanca {
  const antes = aba.celulas.get(chave(l, c));
  const it = interpretar(texto, regiao);
  let estilo = antes?.estilo ?? 0;
  if (it.formato && (planilha.estilos[estilo]?.formato ?? "General") === "General") estilo = estiloDerivado(planilha, estilo, { formato: it.formato });
  if (it.valor === null && !it.formula && !antes) return mudanca(aba, l, c, undefined);
  const fmt = planilha.estilos[estilo]?.formato ?? "General";
  const cel: Celula = { valor: it.valor, texto: "", estilo };
  if (it.formula !== undefined) {
    // O motor de fórmulas ainda não existe: a fórmula é guardada (e salva no arquivo), mas não calculada.
    cel.formula = it.formula;
    cel.texto = "#NOME?";
    cel.erro = true;
    cel.valor = "#NOME?";
  } else cel.texto = formatarValor(it.valor, fmt, regiao);
  return mudanca(aba, l, c, cel);
}

/** Apaga o conteúdo e mantém o estilo (como a tecla Delete no Excel). */
export function mudancaLimpar(aba: Aba, l: number, c: number): Mudanca {
  const antes = aba.celulas.get(chave(l, c));
  if (!antes) return mudanca(aba, l, c, undefined);
  return mudanca(aba, l, c, { valor: null, texto: "", estilo: antes.estilo });
}

/** Troca o estilo de uma célula (cria a célula vazia se preciso). */
export function mudancaEstilo(planilha: Planilha, aba: Aba, l: number, c: number, ajuste: AjusteEstilo, regiao: Regiao = PT_BR): Mudanca {
  const antes = aba.celulas.get(chave(l, c));
  const estilo = estiloDerivado(planilha, antes?.estilo ?? 0, ajuste);
  const depois: Celula = { valor: antes?.valor ?? null, texto: "", estilo };
  if (antes?.erro) depois.erro = true;
  if (antes?.formula !== undefined) depois.formula = antes.formula;
  depois.texto = antes?.erro ? antes.texto : formatarValor(depois.valor, planilha.estilos[estilo]?.formato ?? "General", regiao);
  return mudanca(aba, l, c, depois);
}

export function celulasDoIntervalo(i: Intervalo): Array<[number, number]> {
  const r: Array<[number, number]> = [];
  for (let l = i.l1; l <= i.l2; l++) for (let c = i.c1; c <= i.c2; c++) r.push([l, c]);
  return r;
}

/** Alterna uma propriedade booleana: se TODAS as células já têm, desliga; senão liga (regra do Excel). */
export function alternarEstilo(planilha: Planilha, aba: Aba, i: Intervalo, campo: "negrito" | "italico" | "sublinhado" | "tachado", regiao: Regiao = PT_BR): Mudanca[] {
  const todas = celulasDoIntervalo(i).every(([l, c]) => planilha.estilos[aba.celulas.get(chave(l, c))?.estilo ?? 0]?.[campo]);
  return celulasDoIntervalo(i).map(([l, c]) => mudancaEstilo(planilha, aba, l, c, { [campo]: !todas }, regiao));
}

export type TipoBorda = "todas" | "contorno" | "nenhuma";

/** Bordas finas pretas: em todas as células, só no contorno da seleção, ou nenhuma. */
export function mudancasBordas(planilha: Planilha, aba: Aba, i: Intervalo, tipo: TipoBorda, regiao: Regiao = PT_BR): Mudanca[] {
  const linha: Borda = { estilo: "thin", cor: "#000000" };
  return celulasDoIntervalo(i).map(([l, c]) => {
    if (tipo === "nenhuma") return mudancaEstilo(planilha, aba, l, c, { bordas: {} }, regiao);
    const atual = planilha.estilos[aba.celulas.get(chave(l, c))?.estilo ?? 0]?.bordas ?? {};
    const b = { ...atual };
    const todas = tipo === "todas";
    if (todas || c === i.c1) b.esq = linha;
    if (todas || c === i.c2) b.dir = linha;
    if (todas || l === i.l1) b.cima = linha;
    if (todas || l === i.l2) b.baixo = linha;
    return mudancaEstilo(planilha, aba, l, c, { bordas: b }, regiao);
  });
}

// ---------------------------------------------------------------- ordenar, preencher, ocultar

const vazioV = (x: Valor | undefined): boolean => x === null || x === undefined || x === "";
const rank = (x: Valor | undefined): number => (vazioV(x) ? 3 : typeof x === "number" ? 0 : typeof x === "string" ? 1 : 2);

/** Ordena as linhas do intervalo pela coluna `col`. Números, depois texto, depois lógicos; vazias sempre por último (como o Excel). */
export function mudancasOrdenar(aba: Aba, i: Intervalo, col: number, crescente: boolean): Mudanca[] {
  if (aba.mesclagens.some((m) => m.l1 <= i.l2 && m.l2 >= i.l1 && m.c1 <= i.c2 && m.c2 >= i.c1)) return [];
  const linhas: Array<{ de: number; cels: Array<Celula | undefined> }> = [];
  for (let l = i.l1; l <= i.l2; l++) {
    const cels: Array<Celula | undefined> = [];
    for (let c = i.c1; c <= i.c2; c++) cels.push(aba.celulas.get(chave(l, c)));
    linhas.push({ de: l, cels });
  }
  const k = col - i.c1;
  const ordenadas = [...linhas].sort((a, b) => {
    const va = a.cels[k]?.valor;
    const vb = b.cels[k]?.valor;
    const ra = rank(va);
    const rb = rank(vb);
    if (ra === 3 || rb === 3) return ra === rb ? a.de - b.de : ra === 3 ? 1 : -1;
    let r: number;
    if (ra !== rb) r = ra - rb;
    else if (typeof va === "string" && typeof vb === "string") r = va.localeCompare(vb, "pt-BR", { sensitivity: "base", numeric: true });
    else r = Number(va) - Number(vb);
    return (crescente ? r : -r) || a.de - b.de;
  });
  const m: Mudanca[] = [];
  ordenadas.forEach((o, n) => {
    const l = i.l1 + n;
    o.cels.forEach((cel, j) => {
      const c = i.c1 + j;
      if (aba.celulas.get(chave(l, c)) !== cel) m.push(mudanca(aba, l, c, cel));
    });
  });
  return m;
}

/** Ctrl+D / Ctrl+R: repete a primeira linha (ou coluna) da seleção nas demais. */
export function mudancasPreencher(aba: Aba, i: Intervalo, sentido: "baixo" | "direita"): Mudanca[] {
  const m: Mudanca[] = [];
  if (sentido === "baixo") {
    for (let c = i.c1; c <= i.c2; c++) {
      const origem = aba.celulas.get(chave(i.l1, c));
      for (let l = i.l1 + 1; l <= i.l2; l++) m.push(mudanca(aba, l, c, origem ? { ...origem } : undefined));
    }
  } else {
    for (let l = i.l1; l <= i.l2; l++) {
      const origem = aba.celulas.get(chave(l, i.c1));
      for (let c = i.c1 + 1; c <= i.c2; c++) m.push(mudanca(aba, l, c, origem ? { ...origem } : undefined));
    }
  }
  return m;
}

/** Oculta ou reexibe linhas/colunas. Reexibir também alcança as vizinhas, porque uma oculta não dá para selecionar. */
export function ocultarReexibir(aba: Aba, eixo: "linhas" | "colunas", de: number, ate: number, ocultar: boolean): Comando {
  const alvo = (): Set<number> => (eixo === "linhas" ? aba.ocultaLinhas : aba.ocultaColunas);
  const antes = new Set(alvo());
  return {
    rotulo: ocultar ? "Ocultar" : "Reexibir",
    fazer() {
      const s = alvo();
      for (let k = ocultar ? de : Math.max(0, de - 1); k <= (ocultar ? ate : ate + 1); k++) {
        if (ocultar) s.add(k);
        else s.delete(k);
      }
    },
    desfazer() {
      const s = alvo();
      s.clear();
      for (const k of antes) s.add(k);
    },
  };
}

// ---------------------------------------------------------------- mesclagem

export function mesclar(aba: Aba, i: Intervalo): Comando {
  const antes = aba.mesclagens.map((m) => ({ ...m }));
  const conteudo = [...aba.celulas.entries()].filter(([k]) => {
    const [l, c] = k.split(",").map(Number) as [number, number];
    return l >= i.l1 && l <= i.l2 && c >= i.c1 && c <= i.c2 && !(l === i.l1 && c === i.c1);
  });
  const removidas = conteudo.filter(([, cel]) => cel.valor !== null).map(([k, cel]) => [k, cel] as const);
  return {
    rotulo: "Mesclar células",
    fazer() {
      aba.mesclagens = aba.mesclagens.filter((m) => !(m.l1 <= i.l2 && m.l2 >= i.l1 && m.c1 <= i.c2 && m.c2 >= i.c1));
      aba.mesclagens.push({ ...i });
      for (const [k] of removidas) aba.celulas.delete(k); // o Excel mantém só o valor do canto superior esquerdo
    },
    desfazer() {
      aba.mesclagens = antes.map((m) => ({ ...m }));
      for (const [k, cel] of removidas) aba.celulas.set(k, cel);
    },
  };
}

export function desmesclar(aba: Aba, i: Intervalo): Comando {
  const antes = aba.mesclagens.map((m) => ({ ...m }));
  return {
    rotulo: "Desfazer mesclagem",
    fazer() {
      aba.mesclagens = aba.mesclagens.filter((m) => !(m.l1 <= i.l2 && m.l2 >= i.l1 && m.c1 <= i.c2 && m.c2 >= i.c1));
    },
    desfazer() {
      aba.mesclagens = antes.map((m) => ({ ...m }));
    },
  };
}

// ---------------------------------------------------------------- inserir / excluir linhas e colunas

interface FotoAba {
  celulas: Map<string, Celula>;
  largurasColunas: Map<number, number>;
  alturasLinhas: Map<number, number>;
  mesclagens: Intervalo[];
  ocultaLinhas: Set<number>;
  ocultaColunas: Set<number>;
  congelarLinhas: number;
  congelarColunas: number;
  linhas: number;
  colunas: number;
}

function foto(a: Aba): FotoAba {
  return {
    celulas: new Map(a.celulas), largurasColunas: new Map(a.largurasColunas), alturasLinhas: new Map(a.alturasLinhas),
    mesclagens: a.mesclagens.map((m) => ({ ...m })), ocultaLinhas: new Set(a.ocultaLinhas), ocultaColunas: new Set(a.ocultaColunas),
    congelarLinhas: a.congelarLinhas, congelarColunas: a.congelarColunas, linhas: a.linhas, colunas: a.colunas,
  };
}

function restaurar(a: Aba, f: FotoAba): void {
  a.celulas = new Map(f.celulas);
  a.largurasColunas = new Map(f.largurasColunas);
  a.alturasLinhas = new Map(f.alturasLinhas);
  a.mesclagens = f.mesclagens.map((m) => ({ ...m }));
  a.ocultaLinhas = new Set(f.ocultaLinhas);
  a.ocultaColunas = new Set(f.ocultaColunas);
  a.congelarLinhas = f.congelarLinhas;
  a.congelarColunas = f.congelarColunas;
  a.linhas = f.linhas;
  a.colunas = f.colunas;
}

/** Comando de mudança de estrutura: guarda uma foto antes/depois, então desfazer é sempre exato. */
function comandoEstrutura(aba: Aba, rotulo: string, operar: () => void): Comando {
  let antes: FotoAba | null = null;
  let depois: FotoAba | null = null;
  return {
    rotulo,
    fazer() {
      if (!depois) {
        antes = foto(aba);
        operar();
        depois = foto(aba);
      } else restaurar(aba, depois);
    },
    desfazer() {
      if (antes) restaurar(aba, antes);
    },
  };
}

function deslocar(aba: Aba, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir"): void {
  const mapa = (i: number): number => {
    if (modo === "inserir") return i >= em ? i + n : i;
    return i < em ? i : i >= em + n ? i - n : -1;
  };
  const novas = new Map<string, Celula>();
  for (const [k, cel] of aba.celulas) {
    const [l, c] = k.split(",").map(Number) as [number, number];
    const i = mapa(eixo === "l" ? l : c);
    if (i < 0) continue;
    novas.set(eixo === "l" ? chave(i, c) : chave(l, i), cel);
  }
  aba.celulas = novas;
  const remapMapa = (m: Map<number, number>): Map<number, number> => {
    const r = new Map<number, number>();
    for (const [i, v] of m) {
      const j = mapa(i);
      if (j >= 0) r.set(j, v);
    }
    return r;
  };
  const remapSet = (s: Set<number>): Set<number> => {
    const r = new Set<number>();
    for (const i of s) {
      const j = mapa(i);
      if (j >= 0) r.add(j);
    }
    return r;
  };
  const a1 = eixo === "l" ? "l1" : "c1";
  const a2 = eixo === "l" ? "l2" : "c2";
  const novasM: Intervalo[] = [];
  for (const m of aba.mesclagens) {
    const ini = m[a1];
    const fim = m[a2];
    let ni: number;
    let nf: number;
    if (modo === "inserir") {
      ni = ini >= em ? ini + n : ini;
      nf = fim >= em ? fim + n : fim;
    } else {
      ni = ini < em ? ini : ini >= em + n ? ini - n : em;
      nf = fim < em ? fim : fim >= em + n ? fim - n : em - 1;
    }
    if (nf < ni) continue;
    const nm = { ...m, [a1]: ni, [a2]: nf };
    if (nm.l1 === nm.l2 && nm.c1 === nm.c2) continue;
    novasM.push(nm);
  }
  aba.mesclagens = novasM;
  if (eixo === "l") {
    aba.alturasLinhas = remapMapa(aba.alturasLinhas);
    aba.ocultaLinhas = remapSet(aba.ocultaLinhas);
    aba.congelarLinhas = modo === "inserir" ? (em < aba.congelarLinhas ? aba.congelarLinhas + n : aba.congelarLinhas) : Math.max(0, aba.congelarLinhas - Math.max(0, Math.min(aba.congelarLinhas, em + n) - em));
    aba.linhas = Math.max(0, modo === "inserir" ? aba.linhas + n : aba.linhas - n);
  } else {
    aba.largurasColunas = remapMapa(aba.largurasColunas);
    aba.ocultaColunas = remapSet(aba.ocultaColunas);
    aba.congelarColunas = modo === "inserir" ? (em < aba.congelarColunas ? aba.congelarColunas + n : aba.congelarColunas) : Math.max(0, aba.congelarColunas - Math.max(0, Math.min(aba.congelarColunas, em + n) - em));
    aba.colunas = Math.max(0, modo === "inserir" ? aba.colunas + n : aba.colunas - n);
  }
}

export const inserirLinhas = (aba: Aba, em: number, n = 1): Comando => comandoEstrutura(aba, "Inserir linhas", () => deslocar(aba, "l", em, n, "inserir"));
export const excluirLinhas = (aba: Aba, em: number, n = 1): Comando => comandoEstrutura(aba, "Excluir linhas", () => deslocar(aba, "l", em, n, "excluir"));
export const inserirColunas = (aba: Aba, em: number, n = 1): Comando => comandoEstrutura(aba, "Inserir colunas", () => deslocar(aba, "c", em, n, "inserir"));
export const excluirColunas = (aba: Aba, em: number, n = 1): Comando => comandoEstrutura(aba, "Excluir colunas", () => deslocar(aba, "c", em, n, "excluir"));

// ---------------------------------------------------------------- histórico

/** Pilha de desfazer/refazer. Fazer algo novo descarta o "refazer", como em qualquer editor. */
export class Historico {
  #passados: Comando[] = [];
  #futuros: Comando[] = [];
  readonly #limite: number;

  constructor(limite = 200) {
    this.#limite = limite;
  }

  executar(c: Comando): void {
    c.fazer();
    this.#passados.push(c);
    if (this.#passados.length > this.#limite) this.#passados.shift();
    this.#futuros = [];
  }

  get podeDesfazer(): boolean {
    return this.#passados.length > 0;
  }

  get podeRefazer(): boolean {
    return this.#futuros.length > 0;
  }

  desfazer(): Comando | null {
    const c = this.#passados.pop();
    if (!c) return null;
    c.desfazer();
    this.#futuros.push(c);
    return c;
  }

  refazer(): Comando | null {
    const c = this.#futuros.pop();
    if (!c) return null;
    c.fazer();
    this.#passados.push(c);
    return c;
  }

  limpar(): void {
    this.#passados = [];
    this.#futuros = [];
  }
}
