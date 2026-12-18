import { deslocarFiltro } from "./filtro";
import { chave, type NomeDefinido, type Aba, type Borda, type Celula, type Estilo, type Intervalo, type Flutuante, type RegraCondicional, type Validacao, type Tabela, type Comentario, type Link, type Filtro, type Planilha, type Valor } from "./model";
import { formatarValor, PT_BR, type Regiao } from "./numfmt";
import { serialDeData } from "./datas";
import { indiceParaColuna } from "./xlsx";
import { deslocarReferencias, formulaDeTela, copiarFormula } from "./formulas";

export { serialDeData };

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
  /** Nota e link que acompanham a célula (na classificação eles vão junto com a linha). */
  anexos?: { antes: Anexos; depois: Anexos } | undefined;
}

export interface Anexos {
  nota?: Comentario | undefined;
  link?: Link | undefined;
}

export interface Comando {
  rotulo: string;
  fazer(): void;
  desfazer(): void;
  /**
   * Quais células o comando mexe (fazendo ou desfazendo). Só quem muda apenas células informa isto:
   * com isso o recálculo é parcial; sem isso, recalcula tudo.
   */
  afetadas?: Array<{ aba: Aba; chaves: string[] }> | undefined;
}

/**
 * Aumenta linhas/colunas usadas para caber as células alteradas (o tamanho só cresce aqui).
 * Antes varria todas as células da aba a cada mudança: numa planilha de 100 mil linhas, cada edição levava segundos.
 */
function recontar(aba: Aba, chaves: Iterable<string>): void {
  let l = 0;
  let c = 0;
  for (const k of chaves) {
    const virgula = k.indexOf(",");
    const kl = +k.slice(0, virgula);
    const kc = +k.slice(virgula + 1);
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

function gravar(m: Mudanca, cel: Celula | undefined, anexos?: Anexos): void {
  if (cel) m.aba.celulas.set(m.chave, cel);
  else m.aba.celulas.delete(m.chave);
  if (!anexos) return;
  const guardar = <T>(mapa: Map<string, T> | undefined, v: T | undefined): void => {
    if (v) mapa?.set(m.chave, v);
    else mapa?.delete(m.chave);
  };
  if (anexos.nota || m.aba.comentarios) guardar((m.aba.comentarios ??= new Map()), anexos.nota);
  if (anexos.link || m.aba.links) guardar((m.aba.links ??= new Map()), anexos.link);
}

/** Comando que aplica (e desfaz) um lote de mudanças de célula. */
export function comandoCelulas(rotulo: string, mudancas: Mudanca[]): Comando {
  const porAbaTodas = new Map<Aba, string[]>();
  for (const m of mudancas) (porAbaTodas.get(m.aba) ?? porAbaTodas.set(m.aba, []).get(m.aba)!).push(m.chave);
  return {
    rotulo,
    afetadas: [...porAbaTodas].map(([aba, chaves]) => ({ aba, chaves })),
    fazer() {
      for (const m of mudancas) gravar(m, m.depois, m.anexos?.depois);
      const porAba = new Map<Aba, string[]>();
      for (const m of mudancas) if (m.depois) (porAba.get(m.aba) ?? porAba.set(m.aba, []).get(m.aba)!).push(m.chave);
      for (const [aba, chaves] of porAba) recontar(aba, chaves);
    },
    desfazer() {
      for (const m of [...mudancas].reverse()) gravar(m, m.antes, m.anexos?.antes);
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
    // Guarda no formato do arquivo (inglês); o valor é calculado por `recalcular`. Fórmula mal escrita fica como #NAME?.
    const guardada = formulaDeTela(it.formula, regiao);
    cel.formula = guardada ?? it.formula;
    if (guardada === null) {
      cel.texto = "#NAME?";
      cel.erro = true;
      cel.valor = "#NAME?";
    }
  } else cel.texto = formatarValor(it.valor, fmt, regiao);
  return mudanca(aba, l, c, cel);
}

/** Remove a célula por inteiro (conteúdo e formato). */
export function mudancaRemover(aba: Aba, l: number, c: number): Mudanca {
  return mudanca(aba, l, c, undefined);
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
  return mudancasOrdenarPor(aba, i, [{ c: col, crescente }]);
}

/** Um critério da classificação: coluna (índice da planilha) e sentido. */
export interface NivelOrdem {
  c: number;
  crescente: boolean;
}

/** Classifica as linhas do intervalo por vários critérios (o 2º desempata o 1º, e assim por diante). Vazias vão para o fim. */
export function mudancasOrdenarPor(aba: Aba, i: Intervalo, niveis: NivelOrdem[]): Mudanca[] {
  if (!niveis.length) return [];
  if (aba.mesclagens.some((m) => m.l1 <= i.l2 && m.l2 >= i.l1 && m.c1 <= i.c2 && m.c2 >= i.c1)) return [];
  const linhas: Array<{ de: number; cels: Array<Celula | undefined> }> = [];
  for (let l = i.l1; l <= i.l2; l++) {
    const cels: Array<Celula | undefined> = [];
    for (let c = i.c1; c <= i.c2; c++) cels.push(aba.celulas.get(chave(l, c)));
    linhas.push({ de: l, cels });
  }
  const comparar = (a: (typeof linhas)[number], b: (typeof linhas)[number], k: number, crescente: boolean): number => {
    const va = a.cels[k]?.valor;
    const vb = b.cels[k]?.valor;
    const ra = rank(va);
    const rb = rank(vb);
    if (ra === 3 || rb === 3) return ra === rb ? 0 : ra === 3 ? 1 : -1;
    let r: number;
    if (ra !== rb) r = ra - rb;
    else if (typeof va === "string" && typeof vb === "string") r = va.localeCompare(vb, "pt-BR", { sensitivity: "base", numeric: true });
    else r = Number(va) - Number(vb);
    return crescente ? r : -r;
  };
  const ordenadas = [...linhas].sort((a, b) => {
    for (const n of niveis) {
      const r = comparar(a, b, n.c - i.c1, n.crescente);
      if (r) return r;
    }
    return a.de - b.de;
  });
  const m: Mudanca[] = [];
  ordenadas.forEach((o, n) => {
    const l = i.l1 + n;
    o.cels.forEach((cel, j) => {
      const c = i.c1 + j;
      const aqui = chave(l, c);
      const de = chave(o.de, c);
      const antes: Anexos = { nota: aba.comentarios?.get(aqui), link: aba.links?.get(aqui) };
      const depois: Anexos = { nota: aba.comentarios?.get(de), link: aba.links?.get(de) };
      const anexoMudou = antes.nota !== depois.nota || antes.link !== depois.link;
      if (aba.celulas.get(aqui) !== cel || anexoMudou) {
        const mu = mudanca(aba, l, c, cel);
        if (anexoMudou) mu.anexos = { antes, depois };
        m.push(mu);
      }
    });
  });
  return m;
}

/** Ctrl+D / Ctrl+R: repete a primeira linha (ou coluna) da seleção nas demais. */
export function mudancasPreencher(aba: Aba, i: Intervalo, sentido: "baixo" | "direita"): Mudanca[] {
  const m: Mudanca[] = [];
  const copia = (origem: Celula | undefined, dl: number, dc: number): Celula | undefined =>
    !origem ? undefined : origem.formula === undefined ? { ...origem } : { ...origem, formula: copiarFormula(origem.formula, dl, dc) };
  if (sentido === "baixo") {
    for (let c = i.c1; c <= i.c2; c++) {
      const origem = aba.celulas.get(chave(i.l1, c));
      for (let l = i.l1 + 1; l <= i.l2; l++) m.push(mudanca(aba, l, c, copia(origem, l - i.l1, 0)));
    }
  } else {
    for (let l = i.l1; l <= i.l2; l++) {
      const origem = aba.celulas.get(chave(l, i.c1));
      for (let c = i.c1 + 1; c <= i.c2; c++) m.push(mudanca(aba, l, c, copia(origem, 0, c - i.c1)));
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

/** Tira só a formatação (volta ao estilo padrão) e mantém o valor. */
export function mudancasLimparFormato(planilha: Planilha, aba: Aba, i: Intervalo, regiao: Regiao = PT_BR): Mudanca[] {
  const m: Mudanca[] = [];
  for (const [l, c] of celulasDoIntervalo(i)) {
    const antes = aba.celulas.get(chave(l, c));
    if (!antes || antes.estilo === 0) continue;
    const depois: Celula = { ...antes, estilo: 0 };
    depois.texto = antes.erro ? antes.texto : formatarValor(antes.valor, planilha.estilos[0]?.formato ?? "General", regiao);
    m.push(mudanca(aba, l, c, depois));
  }
  return m;
}

/** Σ: com várias células selecionadas, soma cada coluna na linha de baixo; com uma só, soma os números acima (ou à esquerda). */
export function mudancasAutoSoma(planilha: Planilha, aba: Aba, i: Intervalo, regiao: Regiao = PT_BR): Mudanca[] {
  const num = (l: number, c: number): boolean => typeof aba.celulas.get(chave(l, c))?.valor === "number";
  const ref = (l1: number, c1: number, l2: number, c2: number): string => `${indiceParaColuna(c1)}${l1 + 1}:${indiceParaColuna(c2)}${l2 + 1}`;
  const unica = i.l1 === i.l2 && i.c1 === i.c2;
  if (!unica) {
    const m: Mudanca[] = [];
    for (let c = i.c1; c <= i.c2; c++) {
      let tem = false;
      for (let l = i.l1; l <= i.l2; l++) if (num(l, c)) tem = true;
      if (tem) m.push(mudancaTexto(planilha, aba, i.l2 + 1, c, `=SUM(${ref(i.l1, c, i.l2, c)})`, regiao));
    }
    return m;
  }
  let l = i.l1 - 1;
  while (l >= 0 && num(l, i.c1)) l--;
  if (l + 1 < i.l1) return [mudancaTexto(planilha, aba, i.l1, i.c1, `=SUM(${ref(l + 1, i.c1, i.l1 - 1, i.c1)})`, regiao)];
  let c = i.c1 - 1;
  while (c >= 0 && num(i.l1, c)) c--;
  if (c + 1 < i.c1) return [mudancaTexto(planilha, aba, i.l1, i.c1, `=SUM(${ref(i.l1, c + 1, i.l1, i.c1 - 1)})`, regiao)];
  return [];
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
  nivelLinhas: Map<number, number> | undefined;
  nivelColunas: Map<number, number> | undefined;
  congelarLinhas: number;
  congelarColunas: number;
  linhas: number;
  colunas: number;
  condicionais: RegraCondicional[];
  validacoes: Validacao[];
  tabelas: Tabela[];
  comentarios: Map<string, Comentario> | undefined;
  links: Map<string, Link> | undefined;
  filtro: Filtro | undefined;
  objetos: Array<[Flutuante, { l: number; c: number }]>;
}

function foto(a: Aba): FotoAba {
  return {
    celulas: new Map(a.celulas), largurasColunas: new Map(a.largurasColunas), alturasLinhas: new Map(a.alturasLinhas),
    mesclagens: a.mesclagens.map((m) => ({ ...m })), ocultaLinhas: new Set(a.ocultaLinhas), ocultaColunas: new Set(a.ocultaColunas),
    nivelLinhas: a.nivelLinhas ? new Map(a.nivelLinhas) : undefined, nivelColunas: a.nivelColunas ? new Map(a.nivelColunas) : undefined,
    congelarLinhas: a.congelarLinhas, congelarColunas: a.congelarColunas, linhas: a.linhas, colunas: a.colunas,
    condicionais: [...(a.condicionais ?? [])],
    validacoes: [...(a.validacoes ?? [])],
    tabelas: [...(a.tabelas ?? [])],
    comentarios: a.comentarios ? new Map(a.comentarios) : undefined,
    links: a.links ? new Map(a.links) : undefined,
    filtro: a.filtro,
    objetos: [...(a.graficos ?? []), ...(a.imagens ?? [])].map((o) => [o, { l: o.l, c: o.c }]),
  };
}

function restaurar(a: Aba, f: FotoAba): void {
  a.celulas = new Map(f.celulas);
  a.largurasColunas = new Map(f.largurasColunas);
  a.alturasLinhas = new Map(f.alturasLinhas);
  a.mesclagens = f.mesclagens.map((m) => ({ ...m }));
  a.ocultaLinhas = new Set(f.ocultaLinhas);
  a.ocultaColunas = new Set(f.ocultaColunas);
  a.nivelLinhas = f.nivelLinhas ? new Map(f.nivelLinhas) : undefined;
  a.nivelColunas = f.nivelColunas ? new Map(f.nivelColunas) : undefined;
  a.congelarLinhas = f.congelarLinhas;
  a.congelarColunas = f.congelarColunas;
  a.linhas = f.linhas;
  a.colunas = f.colunas;
  if (a.condicionais || f.condicionais.length) a.condicionais = [...f.condicionais];
  if (a.validacoes || f.validacoes.length) a.validacoes = [...f.validacoes];
  if (a.tabelas || f.tabelas.length) a.tabelas = [...f.tabelas];
  if (a.comentarios || f.comentarios) a.comentarios = f.comentarios ? new Map(f.comentarios) : undefined;
  if (a.links || f.links) a.links = f.links ? new Map(f.links) : undefined;
  for (const [o, p] of f.objetos) Object.assign(o, p);
  if (a.filtro || f.filtro) a.filtro = f.filtro;
}

/** Comando de mudança de estrutura: guarda uma foto antes/depois, então desfazer é sempre exato. */
function comandoEstrutura(aba: Aba, rotulo: string, operar: () => void, planilha?: Planilha): Comando {
  let antes: FotoAba | null = null;
  let depois: FotoAba | null = null;
  // Fórmulas de outras abas também são reescritas, então elas entram na foto.
  const outras = (): Array<[Aba, Map<string, Celula>]> => (planilha ? planilha.abas.filter((a) => a !== aba).map((a) => [a, new Map(a.celulas)] as [Aba, Map<string, Celula>]) : []);
  // listas de nomes são trocadas por inteiro (nunca mexidas no lugar), então guardar a referência basta
  const nomesAgora = (): Array<[{ nomes?: NomeDefinido[] | undefined }, NomeDefinido[] | undefined]> => (planilha ? [planilha, ...planilha.abas].map((d) => [d, d.nomes] as [{ nomes?: NomeDefinido[] | undefined }, NomeDefinido[] | undefined]) : []);
  let nomesAntes: ReturnType<typeof nomesAgora> = [];
  let nomesDepois: ReturnType<typeof nomesAgora> = [];
  const voltaNomes = (l: ReturnType<typeof nomesAgora>): void => {
    for (const [d, n] of l) d.nomes = n;
  };
  let outrasAntes: Array<[Aba, Map<string, Celula>]> = [];
  let outrasDepois: Array<[Aba, Map<string, Celula>]> = [];
  const volta = (l: Array<[Aba, Map<string, Celula>]>): void => {
    for (const [a, m] of l) a.celulas = new Map(m);
  };
  return {
    rotulo,
    fazer() {
      if (!depois) {
        antes = foto(aba);
        outrasAntes = outras();
        nomesAntes = nomesAgora();
        operar();
        depois = foto(aba);
        outrasDepois = outras();
        nomesDepois = nomesAgora();
      } else {
        restaurar(aba, depois);
        volta(outrasDepois);
        voltaNomes(nomesDepois);
      }
    },
    desfazer() {
      if (antes) restaurar(aba, antes);
      volta(outrasAntes);
      voltaNomes(nomesAntes);
    },
  };
}

/** Reescreve as referências das fórmulas de todas as abas depois de inserir/excluir linhas ou colunas. */
function ajustarFormulas(planilha: Planilha | undefined, aba: Aba, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir"): void {
  if (!planilha) return;
  for (const a of planilha.abas) {
    for (const [k, cel] of a.celulas) {
      if (cel.formula === undefined) continue;
      const nova = deslocarReferencias(cel.formula, a.nome, aba.nome, eixo, em, n, modo);
      if (nova !== cel.formula) a.celulas.set(k, { ...cel, formula: nova });
    }
  }
  // nomes definidos também apontam para células
  const ajustar = (dono: { nomes?: NomeDefinido[] | undefined }, abaDoNome: string): void => {
    if (dono.nomes) dono.nomes = dono.nomes.map((x) => ({ ...x, ref: deslocarReferencias(x.ref, abaDoNome, aba.nome, eixo, em, n, modo) }));
  };
  ajustar(planilha, "\u0000");
  for (const a of planilha.abas) ajustar(a, a.nome);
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
  // notas e links andam com a célula
  const remapCelulas = <T,>(m: Map<string, T> | undefined): Map<string, T> | undefined => {
    if (!m) return m;
    const r = new Map<string, T>();
    for (const [k, x] of m) {
      const [l, c] = k.split(",").map(Number) as [number, number];
      const i = mapa(eixo === "l" ? l : c);
      if (i >= 0) r.set(eixo === "l" ? chave(i, c) : chave(l, i), x);
    }
    return r.size ? r : undefined;
  };
  aba.comentarios = remapCelulas(aba.comentarios);
  aba.links = remapCelulas(aba.links);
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
  if (aba.condicionais) {
    const mover = (i: Intervalo): Intervalo | null => {
      const ini = i[a1];
      const fim = i[a2];
      const ni = modo === "inserir" ? (ini >= em ? ini + n : ini) : ini < em ? ini : ini >= em + n ? ini - n : em;
      const nf = modo === "inserir" ? (fim >= em ? fim + n : fim) : fim < em ? fim : fim >= em + n ? fim - n : em - 1;
      return nf < ni ? null : { ...i, [a1]: ni, [a2]: nf };
    };
    aba.condicionais = aba.condicionais.flatMap((r) => {
      const intervalos = r.intervalos.map(mover).filter((x): x is Intervalo => x !== null);
      if (!intervalos.length) return [];
      const formulas = r.formulas?.map((f) => deslocarReferencias(f, aba.nome, aba.nome, eixo, em, n, modo));
      return [{ ...r, intervalos, ...(formulas ? { formulas } : {}) }];
    });
  }
  if (aba.tabelas) {
    aba.tabelas = aba.tabelas.flatMap((t) => {
      const i = t.intervalo;
      const ini = i[a1];
      const fim = i[a2];
      const ni = modo === "inserir" ? (ini >= em ? ini + n : ini) : ini < em ? ini : ini >= em + n ? ini - n : em;
      const nf = modo === "inserir" ? (fim >= em ? fim + n : fim) : fim < em ? fim : fim >= em + n ? fim - n : em - 1;
      // sem o cabeçalho ou sem corpo, a tabela deixa de existir (as células ficam)
      if (nf < ni || (eixo === "l" && t.cabecalho && modo === "excluir" && i.l1 >= em && i.l1 < em + n)) return [];
      const novo = { ...i, [a1]: ni, [a2]: nf };
      let totaisColunas = t.totaisColunas;
      if (eixo === "c" && totaisColunas) {
        const lista = [...totaisColunas];
        if (modo === "inserir" && em > i.c1 && em <= i.c2) lista.splice(em - i.c1, 0, ...Array.from({ length: n }, () => ({})));
        if (modo === "excluir") lista.splice(Math.max(0, em - i.c1), Math.max(0, Math.min(em + n, i.c2 + 1) - Math.max(em, i.c1)));
        totaisColunas = lista;
      }
      return [{ ...t, intervalo: novo, ...(totaisColunas ? { totaisColunas } : {}) }];
    });
  }
  if (aba.validacoes) {
    const mover = (i: Intervalo): Intervalo | null => {
      const ini = i[a1];
      const fim = i[a2];
      const ni = modo === "inserir" ? (ini >= em ? ini + n : ini) : ini < em ? ini : ini >= em + n ? ini - n : em;
      const nf = modo === "inserir" ? (fim >= em ? fim + n : fim) : fim < em ? fim : fim >= em + n ? fim - n : em - 1;
      return nf < ni ? null : { ...i, [a1]: ni, [a2]: nf };
    };
    const ref = (f: string | undefined): string | undefined => (f === undefined || /^"/.test(f) ? f : deslocarReferencias(f, aba.nome, aba.nome, eixo, em, n, modo));
    aba.validacoes = aba.validacoes.flatMap((v) => {
      const intervalos = v.intervalos.map(mover).filter((x): x is Intervalo => x !== null);
      return intervalos.length ? [{ ...v, intervalos, formula1: ref(v.formula1), formula2: ref(v.formula2) }] : [];
    });
  }
  if (aba.filtro) aba.filtro = deslocarFiltro(aba.filtro, eixo, em, n, modo);
  for (const o of [...(aba.graficos ?? []), ...(aba.imagens ?? [])]) {
    const i = o[eixo];
    o[eixo] = modo === "inserir" ? (i >= em ? i + n : i) : i < em ? i : Math.max(em, i - n);
  }
  if (eixo === "l") {
    aba.alturasLinhas = remapMapa(aba.alturasLinhas);
    aba.ocultaLinhas = remapSet(aba.ocultaLinhas);
    if (aba.nivelLinhas) aba.nivelLinhas = remapMapa(aba.nivelLinhas);
    aba.congelarLinhas = modo === "inserir" ? (em < aba.congelarLinhas ? aba.congelarLinhas + n : aba.congelarLinhas) : Math.max(0, aba.congelarLinhas - Math.max(0, Math.min(aba.congelarLinhas, em + n) - em));
    aba.linhas = Math.max(0, modo === "inserir" ? aba.linhas + n : aba.linhas - n);
  } else {
    aba.largurasColunas = remapMapa(aba.largurasColunas);
    aba.ocultaColunas = remapSet(aba.ocultaColunas);
    if (aba.nivelColunas) aba.nivelColunas = remapMapa(aba.nivelColunas);
    aba.congelarColunas = modo === "inserir" ? (em < aba.congelarColunas ? aba.congelarColunas + n : aba.congelarColunas) : Math.max(0, aba.congelarColunas - Math.max(0, Math.min(aba.congelarColunas, em + n) - em));
    aba.colunas = Math.max(0, modo === "inserir" ? aba.colunas + n : aba.colunas - n);
  }
}

const estruturar = (aba: Aba, rotulo: string, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir", planilha?: Planilha): Comando =>
  comandoEstrutura(aba, rotulo, () => {
    deslocar(aba, eixo, em, n, modo);
    ajustarFormulas(planilha, aba, eixo, em, n, modo);
  }, planilha);

/** Com `planilha`, as referências nas fórmulas (de qualquer aba) acompanham o deslocamento. */
export const inserirLinhas = (aba: Aba, em: number, n = 1, planilha?: Planilha): Comando => estruturar(aba, "Inserir linhas", "l", em, n, "inserir", planilha);
export const excluirLinhas = (aba: Aba, em: number, n = 1, planilha?: Planilha): Comando => estruturar(aba, "Excluir linhas", "l", em, n, "excluir", planilha);
export const inserirColunas = (aba: Aba, em: number, n = 1, planilha?: Planilha): Comando => estruturar(aba, "Inserir colunas", "c", em, n, "inserir", planilha);
export const excluirColunas = (aba: Aba, em: number, n = 1, planilha?: Planilha): Comando => estruturar(aba, "Excluir colunas", "c", em, n, "excluir", planilha);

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

// ---------------------------------------------------------------- colar com fórmulas e formatos

export type ModoDeColar = "tudo" | "valores" | "formulas" | "formatos";

/** Células copiadas dentro da própria planilha: a grade (linhas × colunas) e onde ela estava. */
export interface CopiaInterna {
  celulas: Array<Array<Celula | undefined>>;
  l1: number;
  c1: number;
}

/** Guarda uma cópia das células do intervalo (os objetos são clonados: editar depois não muda a cópia). */
export function copiarCelulas(aba: Aba, i: Intervalo): CopiaInterna {
  const celulas: CopiaInterna["celulas"] = [];
  for (let l = i.l1; l <= i.l2; l++) {
    const linha: Array<Celula | undefined> = [];
    for (let c = i.c1; c <= i.c2; c++) {
      const x = aba.celulas.get(chave(l, c));
      if (x) {
        const { derrame: _d, deOrigem: _o, ...resto } = x; // o derrame é da origem, não de quem copia
        linha.push(resto);
      } else linha.push(undefined);
    }
    celulas.push(linha);
  }
  return { celulas, l1: i.l1, c1: i.c1 };
}

/**
 * Cola uma cópia interna a partir de `destino`. `tudo` leva fórmulas (referências deslocadas) e formatos;
 * `valores` leva só o resultado; `formulas` leva fórmulas e valores sem o formato; `formatos` só o formato.
 * Uma célula só copiada se repete por todo o intervalo `alvo` (como no Excel).
 */
export function mudancasColar(planilha: Planilha, aba: Aba, copia: CopiaInterna, alvo: Intervalo, modo: ModoDeColar, regiao: Regiao = PT_BR): Mudanca[] {
  const nl = copia.celulas.length;
  const nc = copia.celulas[0]?.length ?? 0;
  if (!nl || !nc) return [];
  const unica = nl === 1 && nc === 1;
  const l2 = unica ? Math.max(alvo.l2, alvo.l1) : alvo.l1 + nl - 1;
  const c2 = unica ? Math.max(alvo.c2, alvo.c1) : alvo.c1 + nc - 1;
  const m: Mudanca[] = [];
  for (let l = alvo.l1; l <= Math.min(l2, LIM_LINHAS_COLAR); l++) {
    for (let c = alvo.c1; c <= Math.min(c2, LIM_COLUNAS_COLAR); c++) {
      const dl = unica ? 0 : l - alvo.l1;
      const dc = unica ? 0 : c - alvo.c1;
      const origem = copia.celulas[dl]?.[dc];
      const destino = aba.celulas.get(chave(l, c));
      const fmtDe = (estilo: number): string => planilha.estilos[estilo]?.formato ?? "General";
      if (modo === "formatos") {
        const estilo = origem?.estilo ?? 0;
        if (!destino && estilo === 0) continue;
        const cel: Celula = { valor: destino?.valor ?? null, texto: "", estilo };
        if (destino?.erro) cel.erro = true;
        if (destino?.formula !== undefined) cel.formula = destino.formula;
        cel.texto = destino?.erro ? destino.texto : formatarValor(cel.valor, fmtDe(estilo), regiao);
        m.push(mudanca(aba, l, c, cel));
        continue;
      }
      if (modo === "tudo") {
        if (!origem) {
          m.push(mudanca(aba, l, c, undefined));
          continue;
        }
        const cel: Celula = { ...origem };
        if (origem.formula !== undefined) cel.formula = copiarFormula(origem.formula, l - (copia.l1 + dl), c - (copia.c1 + dc));
        m.push(mudanca(aba, l, c, cel));
        continue;
      }
      // valores ou fórmulas: mantém o formato de quem recebe
      const estilo = destino?.estilo ?? 0;
      if (!origem) {
        m.push(destino ? mudancaLimpar(aba, l, c) : mudanca(aba, l, c, undefined));
        continue;
      }
      const cel: Celula = { valor: origem.valor, texto: origem.texto, estilo };
      if (origem.erro) cel.erro = true;
      if (modo === "formulas" && origem.formula !== undefined) cel.formula = copiarFormula(origem.formula, l - (copia.l1 + dl), c - (copia.c1 + dc));
      if (!origem.erro) cel.texto = formatarValor(origem.valor, fmtDe(estilo), regiao);
      m.push(mudanca(aba, l, c, cel));
    }
  }
  return m;
}

const LIM_LINHAS_COLAR = 1048575;
const LIM_COLUNAS_COLAR = 16383;
