import { dataDeSerial, serialDeAgora, serialDeData } from "./datas";
import { chave, type Aba, type Celula, type Planilha } from "./model";
import { formatarValor, PT_BR, type Regiao } from "./numfmt";
import { colunaParaIndice, indiceParaColuna } from "./xlsx";

/** Motor de fórmulas: lê "=SOMA(A1:A3)*2", entende nomes em português e inglês, e calcula. */

export class ErroF {
  constructor(readonly codigo: string) {}
}
export const E = { NA: new ErroF("#N/A"), VALUE: new ErroF("#VALUE!"), REF: new ErroF("#REF!"), DIV0: new ErroF("#DIV/0!"), NAME: new ErroF("#NAME?"), NUM: new ErroF("#NUM!") };
export type Escalar = number | string | boolean | null | ErroF;
export type V = Escalar | Escalar[][];

// ------------------------------------------------------------------ nomes de funções (português -> inglês)

const PT: Record<string, string> = {
  SOMA: "SUM", MEDIA: "AVERAGE", MINIMO: "MIN", MAXIMO: "MAX", "CONT.NUM": "COUNT", "CONT.VALORES": "COUNTA", "CONTAR.VAZIO": "COUNTBLANK",
  SE: "IF", SEERRO: "IFERROR", SES: "IFS", E: "AND", OU: "OR", NAO: "NOT", ARRED: "ROUND", "ARREDONDAR.PARA.CIMA": "ROUNDUP", "ARREDONDAR.PARA.BAIXO": "ROUNDDOWN",
  POTENCIA: "POWER", RAIZ: "SQRT", "SOMASE": "SUMIF", SOMASES: "SUMIFS", "CONT.SE": "COUNTIF", "CONT.SES": "COUNTIFS", MEDIASE: "AVERAGEIF", SOMARPRODUTO: "SUMPRODUCT",
  PROCV: "VLOOKUP", PROCH: "HLOOKUP", INDICE: "INDEX", CORRESP: "MATCH", ESCOLHER: "CHOOSE", PROCX: "XLOOKUP", ESQUERDA: "LEFT", DIREITA: "RIGHT", "EXT.TEXTO": "MID",
  "NUM.CARACT": "LEN", MAIUSCULA: "UPPER", MINUSCULA: "LOWER", "PRI.MAIUSCULA": "PROPER", ARRUMAR: "TRIM", CONCATENAR: "CONCATENATE", TEXTO: "TEXT", VALOR: "VALUE",
  EXATO: "EXACT", "E.NUM": "ISNUMBER", "E.TEXTO": "ISTEXT", "ECEL.VAZIA": "ISBLANK", EERRO: "ISERROR", "E.NAO.DISP": "ISNA", "NAO.DISP": "NA", HOJE: "TODAY", AGORA: "NOW",
  DATA: "DATE", ANO: "YEAR", MES: "MONTH", DIA: "DAY", "DIA.DA.SEMANA": "WEEKDAY", MED: "MEDIAN", MAIOR: "LARGE", MENOR: "SMALL", SUBSTITUIR: "SUBSTITUTE", LOCALIZAR: "SEARCH",
  PROCURAR: "FIND", MUDAR: "REPLACE", INT: "INT", MOD: "MOD", ABS: "ABS", PI: "PI", REPT: "REPT", UNIRTEXTO: "TEXTJOIN", TETO: "CEILING", ASSOALHO: "FLOOR", TRUNCAR: "TRUNC",
  SINAL: "SIGN", LN: "LN", LOG: "LOG", LOG10: "LOG10", EXP: "EXP", ORDEM: "RANK", "CONT.NÚM": "COUNT", VERDADEIRO: "TRUE", FALSO: "FALSE",
};
const semAcento = (s: string): string => s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase();
const PT_NORM: Record<string, string> = Object.fromEntries(Object.entries(PT).map(([k, v]) => [semAcento(k), v]));
const EN_PARA_PT: Record<string, string> = {};
for (const [pt, en] of Object.entries(PT)) if (!(en in EN_PARA_PT) && !pt.includes("NÚM")) EN_PARA_PT[en] = pt;
// nomes com acento, como o Excel em português mostra
Object.assign(EN_PARA_PT, { AVERAGE: "MÉDIA", MIN: "MÍNIMO", MAX: "MÁXIMO", NOT: "NÃO", POWER: "POTÊNCIA", SQRT: "RAIZ", INDEX: "ÍNDICE", MATCH: "CORRESP", MID: "EXT.TEXTO", LEN: "NÚM.CARACT", UPPER: "MAIÚSCULA", LOWER: "MINÚSCULA", PROPER: "PRI.MAIÚSCULA", VALUE: "VALOR", ISNUMBER: "ÉNÚM", ISTEXT: "ÉTEXTO", ISBLANK: "ÉCÉL.VAZIA", ISERROR: "ÉERRO", ISNA: "É.NÃO.DISP", NA: "NÃO.DISP", MONTH: "MÊS", COUNT: "CONT.NÚM", COUNTBLANK: "CONTAR.VAZIO", ROUNDUP: "ARREDONDAR.PARA.CIMA", ROUNDDOWN: "ARREDONDAR.PARA.BAIXO" });

export function nomeEmIngles(nome: string): string {
  const n = semAcento(nome);
  return PT_NORM[n] ?? n;
}

// ------------------------------------------------------------------ análise (texto -> árvore)

export interface Modo {
  decimal: "." | ",";
  sep: "," | ";";
}
export const MODO_ARQUIVO: Modo = { decimal: ".", sep: "," };
export const modoDaRegiao = (r: Regiao): Modo => (r.decimal === "," ? { decimal: ",", sep: ";" } : MODO_ARQUIVO);

export interface Ponto {
  l: number;
  c: number;
  absL: boolean;
  absC: boolean;
}
export type Nodo =
  | { t: "num"; v: number }
  | { t: "str"; v: string }
  | { t: "bool"; v: boolean }
  | { t: "err"; v: string }
  | { t: "ref"; aba: string | null; p: Ponto }
  | { t: "range"; aba: string | null; a: Ponto; b: Ponto }
  | { t: "un"; op: "-" | "+"; x: Nodo }
  | { t: "pct"; x: Nodo }
  | { t: "bin"; op: string; a: Nodo; b: Nodo }
  | { t: "fn"; nome: string; args: Nodo[] }
  | { t: "vazio" };

export class ErroDeSintaxe extends Error {}

const LIM_L = 1_048_575;
const LIM_C = 16_383;

function ponto(txt: string): Ponto | null {
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(txt);
  if (!m) return null;
  const c = colunaParaIndice(m[2]!);
  const l = Number(m[4]) - 1;
  if (c > LIM_C || l < 0 || l > LIM_L) return null;
  return { l, c, absC: m[1] === "$", absL: m[3] === "$" };
}

class Leitor {
  i = 0;
  constructor(readonly s: string, readonly modo: Modo) {}
  esp(): void {
    while (this.i < this.s.length && /\s/.test(this.s[this.i]!)) this.i++;
  }
  prox(): string {
    return this.s[this.i] ?? "";
  }
  casa(re: RegExp): RegExpExecArray | null {
    const r = new RegExp(re.source, "y");
    r.lastIndex = this.i;
    return r.exec(this.s);
  }
}

const NIVEIS: string[][] = [["=", "<>", "<", ">", "<=", ">="], ["&"], ["+", "-"], ["*", "/"], ["^"]];

function parseExpr(l: Leitor, nivel = 0): Nodo {
  if (nivel >= NIVEIS.length) return parseUnario(l);
  let a = parseExpr(l, nivel + 1);
  for (;;) {
    l.esp();
    const op = ["<>", "<=", ">=", "=", "<", ">", "&", "+", "-", "*", "/", "^"].find((o) => l.s.startsWith(o, l.i));
    if (!op || !NIVEIS[nivel]!.includes(op)) return a;
    l.i += op.length;
    const b = parseExpr(l, nivel + 1);
    a = { t: "bin", op, a, b };
  }
}

function parseUnario(l: Leitor): Nodo {
  l.esp();
  const c = l.prox();
  if (c === "-" || c === "+") {
    l.i++;
    return { t: "un", op: c, x: parseUnario(l) };
  }
  let x = parsePrimario(l);
  l.esp();
  while (l.prox() === "%") {
    l.i++;
    x = { t: "pct", x };
    l.esp();
  }
  return x;
}

function parseArgs(l: Leitor): Nodo[] {
  const args: Nodo[] = [];
  l.esp();
  if (l.prox() === ")") {
    l.i++;
    return args;
  }
  for (;;) {
    l.esp();
    if (l.prox() === l.modo.sep || l.prox() === ")") args.push({ t: "vazio" });
    else args.push(parseExpr(l));
    l.esp();
    if (l.prox() === l.modo.sep) {
      l.i++;
      continue;
    }
    if (l.prox() === ")") {
      l.i++;
      return args;
    }
    throw new ErroDeSintaxe(`Esperava ${l.modo.sep} ou ) na posição ${l.i}`);
  }
}

function parsePrimario(l: Leitor): Nodo {
  l.esp();
  const c = l.prox();
  if (c === "(") {
    l.i++;
    const x = parseExpr(l);
    l.esp();
    if (l.prox() !== ")") throw new ErroDeSintaxe("Falta )");
    l.i++;
    return x;
  }
  if (c === '"') {
    let j = l.i + 1;
    let t = "";
    for (;;) {
      if (j >= l.s.length) throw new ErroDeSintaxe("Texto sem aspas finais");
      if (l.s[j] === '"') {
        if (l.s[j + 1] === '"') {
          t += '"';
          j += 2;
          continue;
        }
        break;
      }
      t += l.s[j++];
    }
    l.i = j + 1;
    return { t: "str", v: t };
  }
  const num = l.casa(l.modo.decimal === "," ? /(?:\d+(?:,\d*)?|,\d+)(?:[eE][+-]?\d+)?/ : /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/);
  // um número só vale se não for o começo de uma referência (A1) nem de uma linha inteira (1:1)
  if (num && !l.casa(/\d+:\d+/)) {
    l.i += num[0].length;
    return { t: "num", v: Number(num[0].replace(",", ".")) };
  }
  const er = l.casa(/#(?:N\/A|VALUE!|REF!|DIV\/0!|NAME\?|NUM!|NULL!|N\/D|VALOR!|NOME\?|NÚM!)/i);
  if (er) {
    l.i += er[0].length;
    return { t: "err", v: er[0].toUpperCase() };
  }
  // [planilha!] referência ou intervalo
  const aba = l.casa(/(?:'((?:[^']|'')+)'|([A-Za-zÀ-ÿ_][\wÀ-ÿ.]*))!/);
  let nomeAba: string | null = null;
  const ini = l.i;
  if (aba) {
    nomeAba = (aba[1] !== undefined ? aba[1].replace(/''/g, "'") : aba[2]) ?? null;
    l.i += aba[0].length;
  }
  const colInt = l.casa(/(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})(?![\w(])/);
  if (colInt) {
    const a = ponto(`${colInt[1]}1`);
    const b = ponto(`${colInt[2]}1`);
    if (a && b) {
      l.i += colInt[0].length;
      return { t: "range", aba: nomeAba, a: { ...a, l: 0, absL: true }, b: { ...b, l: LIM_L, absL: true } };
    }
  }
  const linInt = l.casa(/(\$?\d+):(\$?\d+)(?![\w(])/);
  if (linInt) {
    l.i += linInt[0].length;
    return { t: "range", aba: nomeAba, a: { l: Number(linInt[1]!.replace("$", "")) - 1, c: 0, absL: linInt[1]!.startsWith("$"), absC: true }, b: { l: Number(linInt[2]!.replace("$", "")) - 1, c: LIM_C, absL: linInt[2]!.startsWith("$"), absC: true } };
  }
  const celula = l.casa(/\$?[A-Za-z]{1,3}\$?\d+(?![\w(.])/);
  if (celula) {
    const a = ponto(celula[0]);
    if (a) {
      l.i += celula[0].length;
      if (l.prox() === ":") {
        const seg = l.casa(/:(\$?[A-Za-z]{1,3}\$?\d+)(?![\w(.])/);
        const b = seg ? ponto(seg[1]!) : null;
        if (seg && b) {
          l.i += seg[0].length;
          return { t: "range", aba: nomeAba, a, b };
        }
      }
      return { t: "ref", aba: nomeAba, p: a };
    }
  }
  if (aba) throw new ErroDeSintaxe(`Referência inválida depois de ${l.s.slice(ini, l.i)}`);
  const id = l.casa(/[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*/);
  if (id) {
    l.i += id[0].length;
    if (l.prox() === "(") {
      l.i++;
      return { t: "fn", nome: nomeEmIngles(id[0]), args: parseArgs(l) };
    }
    const n = nomeEmIngles(id[0]);
    if (n === "TRUE") return { t: "bool", v: true };
    if (n === "FALSE") return { t: "bool", v: false };
    return { t: "err", v: "#NAME?" };
  }
  throw new ErroDeSintaxe(`Caractere inesperado "${c}" na posição ${l.i}`);
}

/** Lê uma fórmula (sem o "="). Lança ErroDeSintaxe se estiver mal formada. */
export function analisar(texto: string, modo: Modo = MODO_ARQUIVO): Nodo {
  const l = new Leitor(texto, modo);
  const n = parseExpr(l);
  l.esp();
  if (l.i < texto.length) throw new ErroDeSintaxe(`Sobrou "${texto.slice(l.i)}"`);
  return n;
}

// ------------------------------------------------------------------ árvore -> texto

const prec = (op: string): number => NIVEIS.findIndex((n) => n.includes(op));

function refTexto(p: Ponto): string {
  return `${p.absC ? "$" : ""}${indiceParaColuna(p.c)}${p.absL ? "$" : ""}${p.l + 1}`;
}
const abaTexto = (a: string | null): string => (a === null ? "" : /^[A-Za-z_][\w.]*$/.test(a) ? `${a}!` : `'${a.replace(/'/g, "''")}'!`);

export function paraTexto(n: Nodo, modo: Modo = MODO_ARQUIVO, nomes: "en" | "pt" = "en", pai = -1): string {
  const rec = (x: Nodo, p = -1): string => paraTexto(x, modo, nomes, p);
  switch (n.t) {
    case "num": return String(n.v).replace(".", modo.decimal);
    case "str": return `"${n.v.replace(/"/g, '""')}"`;
    case "bool": return nomes === "pt" ? (n.v ? "VERDADEIRO" : "FALSO") : n.v ? "TRUE" : "FALSE";
    case "err": return n.v;
    case "vazio": return "";
    case "ref": return abaTexto(n.aba) + refTexto(n.p);
    case "range": {
      if (n.a.l === 0 && n.b.l === LIM_L) return `${abaTexto(n.aba)}${n.a.absC ? "$" : ""}${indiceParaColuna(n.a.c)}:${n.b.absC ? "$" : ""}${indiceParaColuna(n.b.c)}`;
      if (n.a.c === 0 && n.b.c === LIM_C) return `${abaTexto(n.aba)}${n.a.absL ? "$" : ""}${n.a.l + 1}:${n.b.absL ? "$" : ""}${n.b.l + 1}`;
      return `${abaTexto(n.aba)}${refTexto(n.a)}:${refTexto(n.b)}`;
    }
    case "un": return `${n.op}${rec(n.x, 9)}`;
    case "pct": return `${rec(n.x, 9)}%`;
    case "fn": return `${nomes === "pt" ? (EN_PARA_PT[n.nome] ?? n.nome) : n.nome}(${n.args.map((a) => rec(a)).join(modo.sep)})`;
    case "bin": {
      const p = prec(n.op);
      const s = `${rec(n.a, p)}${n.op}${rec(n.b, p + 1)}`;
      return p < pai ? `(${s})` : s;
    }
  }
}

/** Fórmula guardada no arquivo (inglês) -> o que se mostra ao editar (idioma da região). */
export function formulaParaTela(formula: string, r: Regiao): string {
  try {
    return paraTexto(analisar(formula), modoDaRegiao(r), r.decimal === "," ? "pt" : "en");
  } catch {
    return formula;
  }
}

/** O que a pessoa digitou (sem "=") -> forma guardada. Devolve null se estiver mal formada. */
export function formulaDeTela(texto: string, r: Regiao): string | null {
  try {
    return paraTexto(analisar(texto, modoDaRegiao(r)));
  } catch {
    return null;
  }
}

// ------------------------------------------------------------------ ajuste de referências (inserir/excluir)

/** Reescreve as referências de uma fórmula quando linhas/colunas de `abaAlvo` são inseridas ou excluídas. */
export function deslocarReferencias(formula: string, abaDaFormula: string, abaAlvo: string, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir"): string {
  let ast: Nodo;
  try {
    ast = analisar(formula);
  } catch {
    return formula;
  }
  const mapa = (i: number): number => (modo === "inserir" ? (i >= em ? i + n : i) : i < em ? i : i >= em + n ? i - n : -1);
  const visita = (x: Nodo): Nodo => {
    switch (x.t) {
      case "ref": {
        if ((x.aba ?? abaDaFormula) !== abaAlvo) return x;
        const j = mapa(x.p[eixo]);
        return j < 0 ? { t: "err", v: "#REF!" } : { ...x, p: { ...x.p, [eixo]: j } };
      }
      case "range": {
        if ((x.aba ?? abaDaFormula) !== abaAlvo) return x;
        const ini = x.a[eixo];
        const fim = x.b[eixo];
        let ni: number;
        let nf: number;
        if (modo === "inserir") {
          ni = ini >= em ? ini + n : ini;
          nf = fim >= em ? Math.min(fim + n, eixo === "l" ? LIM_L : LIM_C) : fim;
        } else {
          ni = ini < em ? ini : ini >= em + n ? ini - n : em;
          nf = fim < em ? fim : fim >= em + n ? fim - n : em - 1;
          if (nf < ni) return { t: "err", v: "#REF!" };
        }
        return { ...x, a: { ...x.a, [eixo]: ni }, b: { ...x.b, [eixo]: nf } };
      }
      case "un": return { ...x, x: visita(x.x) };
      case "pct": return { ...x, x: visita(x.x) };
      case "bin": return { ...x, a: visita(x.a), b: visita(x.b) };
      case "fn": return { ...x, args: x.args.map(visita) };
      default: return x;
    }
  };
  return paraTexto(visita(ast));
}

/** Aplica `f` a cada referência da árvore. */
function mapearRefs(n: Nodo, f: (x: Extract<Nodo, { t: "ref" | "range" }>) => Nodo): Nodo {
  const v = (x: Nodo): Nodo => mapearRefs(x, f);
  switch (n.t) {
    case "ref": case "range": return f(n);
    case "un": return { ...n, x: v(n.x) };
    case "pct": return { ...n, x: v(n.x) };
    case "bin": return { ...n, a: v(n.a), b: v(n.b) };
    case "fn": return { ...n, args: n.args.map(v) };
    default: return n;
  }
}

/** Move as referências relativas (sem $), como o Excel ao copiar ou arrastar uma fórmula. */
export function deslocarRelativas(n: Nodo, dl: number, dc: number): Nodo {
  return mapearRefs(n, (x) => {
    // coluna inteira (A:A) não anda para baixo, nem linha inteira (1:1) para o lado
    const colunaInteira = x.t === "range" && x.a.l === 0 && x.b.l === LIM_L;
    const linhaInteira = x.t === "range" && x.a.c === 0 && x.b.c === LIM_C;
    const ponto = (p: Ponto): Ponto => ({ ...p, l: p.absL || colunaInteira ? p.l : p.l + dl, c: p.absC || linhaInteira ? p.c : p.c + dc });
    const fora = (p: Ponto): boolean => p.l < 0 || p.c < 0 || p.l > LIM_L || p.c > LIM_C;
    if (x.t === "ref") {
      const p = ponto(x.p);
      return fora(p) ? { t: "err", v: "#REF!" } : { ...x, p };
    }
    const a = ponto(x.a);
    const b = ponto(x.b);
    return fora(a) || fora(b) ? { t: "err", v: "#REF!" } : { ...x, a, b };
  });
}

export function copiarFormula(formula: string, dl: number, dc: number): string {
  try {
    return paraTexto(deslocarRelativas(analisar(formula), dl, dc));
  } catch {
    return formula;
  }
}

/** Ajusta as referências quando uma aba é renomeada (`para`) ou excluída (`para` null vira #REF!). */
export function renomearAbaNaFormula(formula: string, de: string, para: string | null): string {
  let n: Nodo;
  try {
    n = analisar(formula);
  } catch {
    return formula;
  }
  let mudou = false;
  const novo = mapearRefs(n, (x) => {
    if (x.aba === null || x.aba.toLowerCase() !== de.toLowerCase()) return x;
    mudou = true;
    return para === null ? { t: "err", v: "#REF!" } : { ...x, aba: para };
  });
  return mudou ? paraTexto(novo) : formula;
}

// ------------------------------------------------------------------ cálculo

class NaoSuportada extends Error {}

export interface Contexto {
  p: Planilha;
  aba: number;
  regiao: Regiao;
  agora: Date;
  valorDe(aba: number, l: number, c: number): Escalar;
}

const ehErro = (x: unknown): x is ErroF => x instanceof ErroF;
const ehMatriz = (x: V): x is Escalar[][] => Array.isArray(x);
const primeiro = (x: V): Escalar => (ehMatriz(x) ? (x[0]?.[0] ?? null) : x);

function paraNumero(x: V): number | ErroF {
  const v = primeiro(x);
  if (ehErro(v)) return v;
  if (v === null) return 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  const t = v.trim().replace(",", ".");
  if (t !== "" && /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?%?$/i.test(t)) return t.endsWith("%") ? Number(t.slice(0, -1)) / 100 : Number(t);
  return E.VALUE;
}

function paraTextoV(x: V, r: Regiao): string | ErroF {
  const v = primeiro(x);
  if (ehErro(v)) return v;
  if (v === null) return "";
  if (typeof v === "number") return formatarValor(v, "General", r);
  if (typeof v === "boolean") return r.decimal === "," ? (v ? "VERDADEIRO" : "FALSO") : v ? "TRUE" : "FALSE";
  return v;
}

function paraBool(x: V): boolean | ErroF {
  const v = primeiro(x);
  if (ehErro(v)) return v;
  if (v === null) return false;
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  const u = semAcento(v);
  if (u === "TRUE" || u === "VERDADEIRO") return true;
  if (u === "FALSE" || u === "FALSO") return false;
  return E.VALUE;
}

const ordemTipo = (v: Escalar): number => (typeof v === "number" || v === null ? 0 : typeof v === "string" ? 1 : 2);

function comparar(a: Escalar, b: Escalar): number {
  const va = a === null ? (typeof b === "string" ? "" : 0) : a;
  const vb = b === null ? (typeof a === "string" ? "" : 0) : b;
  const ta = ordemTipo(va as Escalar);
  const tb = ordemTipo(vb as Escalar);
  if (ta !== tb) return ta - tb;
  if (typeof va === "string" && typeof vb === "string") return va.localeCompare(vb, "pt-BR", { sensitivity: "base" });
  return Number(va) - Number(vb);
}

function achatar(x: V): Escalar[] {
  return ehMatriz(x) ? x.flat() : [x];
}

function mapear(x: V, y: V, f: (a: Escalar, b: Escalar) => Escalar): V {
  if (!ehMatriz(x) && !ehMatriz(y)) return f(x, y);
  const lx = ehMatriz(x) ? x.length : 1;
  const ly = ehMatriz(y) ? y.length : 1;
  const cx = ehMatriz(x) ? (x[0]?.length ?? 0) : 1;
  const cy = ehMatriz(y) ? (y[0]?.length ?? 0) : 1;
  const nl = Math.max(lx, ly);
  const nc = Math.max(cx, cy);
  const pega = (m: V, l: number, c: number, nlm: number, ncm: number): Escalar => (ehMatriz(m) ? (m[nlm === 1 ? 0 : l]?.[ncm === 1 ? 0 : c] ?? E.NA) : m);
  const out: Escalar[][] = [];
  for (let l = 0; l < nl; l++) {
    const linha: Escalar[] = [];
    for (let c = 0; c < nc; c++) linha.push(f(pega(x, l, c, lx, cx), pega(y, l, c, ly, cy)));
    out.push(linha);
  }
  return out;
}

function operar(op: string, x: V, y: V, r: Regiao): V {
  return mapear(x, y, (a, b) => {
    if (ehErro(a)) return a;
    if (ehErro(b)) return b;
    if (op === "&") {
      const ta = paraTextoV(a, r);
      const tb = paraTextoV(b, r);
      return ehErro(ta) ? ta : ehErro(tb) ? tb : ta + tb;
    }
    if (["=", "<>", "<", ">", "<=", ">="].includes(op)) {
      const k = comparar(a, b);
      return op === "=" ? k === 0 : op === "<>" ? k !== 0 : op === "<" ? k < 0 : op === ">" ? k > 0 : op === "<=" ? k <= 0 : k >= 0;
    }
    const na = paraNumero(a);
    const nb = paraNumero(b);
    if (ehErro(na)) return na;
    if (ehErro(nb)) return nb;
    switch (op) {
      case "+": return na + nb;
      case "-": return na - nb;
      case "*": return na * nb;
      case "/": return nb === 0 ? E.DIV0 : na / nb;
      default: {
        const p = Math.pow(na, nb);
        return Number.isFinite(p) ? p : E.NUM;
      }
    }
  });
}

// critérios de SOMASE / CONT.SE ...
function criterio(c: Escalar): (v: Escalar) => boolean {
  if (typeof c === "number") return (v) => typeof v === "number" && v === c;
  if (typeof c === "boolean") return (v) => v === c;
  if (c === null) return (v) => v === null || v === "";
  if (ehErro(c)) return (v) => ehErro(v) && v.codigo === c.codigo;
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(c)!;
  const op = m[1] ?? "=";
  const resto = m[2]!;
  const n = Number(resto.replace(",", "."));
  const numerico = resto.trim() !== "" && Number.isFinite(n);
  if (numerico) {
    return (v) => {
      const x = typeof v === "number" ? v : null;
      if (x === null) return op === "<>";
      return op === "=" ? x === n : op === "<>" ? x !== n : op === "<" ? x < n : op === ">" ? x > n : op === "<=" ? x <= n : x >= n;
    };
  }
  const re = new RegExp(`^${resto.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/~\*/g, "\u0001").replace(/~\?/g, "\u0002").replace(/\*/g, ".*").replace(/\?/g, ".").replace(/\u0001/g, "\\*").replace(/\u0002/g, "\\?")}$`, "i");
  if (op === "=" || op === "<>") {
    return (v) => {
      const t = v === null ? "" : typeof v === "string" ? v : null;
      const ok = t !== null && re.test(t);
      return op === "=" ? ok : !ok;
    };
  }
  return (v) => {
    if (typeof v !== "string") return false;
    const k = v.localeCompare(resto, "pt-BR", { sensitivity: "base" });
    return op === "<" ? k < 0 : op === ">" ? k > 0 : op === "<=" ? k <= 0 : k >= 0;
  };
}

type Fn = (a: Nodo[], c: Contexto) => V;

export function avaliar(n: Nodo, c: Contexto): V {
  const ev = (x: Nodo): V => avaliar(x, c);
  switch (n.t) {
    case "num": return n.v;
    case "str": return n.v;
    case "bool": return n.v;
    case "vazio": return null;
    case "err": return new ErroF(n.v === "#N/D" ? "#N/A" : n.v === "#VALOR!" ? "#VALUE!" : n.v === "#NOME?" ? "#NAME?" : n.v === "#NÚM!" ? "#NUM!" : n.v);
    case "ref": {
      const i = abaIndice(c, n.aba);
      return i < 0 ? E.REF : c.valorDe(i, n.p.l, n.p.c);
    }
    case "range": {
      const i = abaIndice(c, n.aba);
      if (i < 0) return E.REF;
      const aba = c.p.abas[i]!;
      const l1 = Math.min(n.a.l, n.b.l);
      const l2 = Math.min(Math.max(n.a.l, n.b.l), Math.max(l1, aba.linhas - 1));
      const c1 = Math.min(n.a.c, n.b.c);
      const c2 = Math.min(Math.max(n.a.c, n.b.c), Math.max(c1, aba.colunas - 1));
      const out: Escalar[][] = [];
      for (let l = l1; l <= l2; l++) {
        const linha: Escalar[] = [];
        for (let k = c1; k <= c2; k++) linha.push(c.valorDe(i, l, k));
        out.push(linha);
      }
      return out;
    }
    case "un": {
      const x = ev(n.x);
      return n.op === "+" ? x : mapear(x, 0, (a) => {
        const k = paraNumero(a);
        return ehErro(k) ? k : -k;
      });
    }
    case "pct": return mapear(ev(n.x), 0, (a) => {
      const k = paraNumero(a);
      return ehErro(k) ? k : k / 100;
    });
    case "bin": return operar(n.op, ev(n.a), ev(n.b), c.regiao);
    case "fn": {
      const f = FUNCOES[n.nome];
      if (!f) throw new NaoSuportada(n.nome);
      return f(n.args, c);
    }
  }
}

function abaIndice(c: Contexto, nome: string | null): number {
  if (nome === null) return c.aba;
  return c.p.abas.findIndex((a) => a.nome.toLowerCase() === nome.toLowerCase());
}

// ---- funções

const forte = (f: (v: V[], c: Contexto) => V): Fn => (a, c) => f(a.map((x) => avaliar(x, c)), c);
const numeros = (vs: V[], contarTexto = false): number[] | ErroF => {
  const out: number[] = [];
  for (const v of vs) {
    for (const x of achatar(v)) {
      if (ehErro(x)) return x;
      if (typeof x === "number") out.push(x);
      else if (!ehMatriz(v) && contarTexto) {
        const k = paraNumero(x);
        if (ehErro(k)) return k;
        out.push(k);
      }
    }
  }
  return out;
};
const comNum = (f: (n: number[]) => V, contarTexto = true): Fn => forte((vs) => {
  const n = numeros(vs, contarTexto);
  return ehErro(n) ? n : f(n);
});
const um = (f: (x: number) => number | ErroF): Fn => forte(([a]) => {
  const x = paraNumero(a ?? null);
  if (ehErro(x)) return x;
  const r = f(x);
  return typeof r === "number" && !Number.isFinite(r) ? E.NUM : r;
});
const dois = (f: (x: number, y: number) => number | ErroF): Fn => forte(([a, b]) => {
  const x = paraNumero(a ?? null);
  const y = paraNumero(b ?? null);
  if (ehErro(x)) return x;
  if (ehErro(y)) return y;
  const r = f(x, y);
  return typeof r === "number" && !Number.isFinite(r) ? E.NUM : r;
});
const arred = (x: number, d: number, modo: "r" | "c" | "b"): number => {
  const k = Math.pow(10, d);
  const y = x * k;
  const v = modo === "r" ? Math.sign(y) * Math.round(Math.abs(y) + 1e-9) : modo === "c" ? Math.sign(y) * Math.ceil(Math.abs(y) - 1e-9) : Math.sign(y) * Math.floor(Math.abs(y) + 1e-9);
  return v / k;
};
const texto1 = (f: (t: string, c: Contexto) => V): Fn => (a, c) => {
  const t = paraTextoV(avaliar(a[0] ?? { t: "vazio" }, c), c.regiao);
  return ehErro(t) ? t : f(t, c);
};
const matriz = (x: V): Escalar[][] => (ehMatriz(x) ? x : [[x]]);

function condicoes(args: V[], ini: number): Array<(l: number, k: number) => boolean> | ErroF {
  const out: Array<(l: number, k: number) => boolean> = [];
  for (let i = ini; i + 1 < args.length; i += 2) {
    const m = matriz(args[i]!);
    const f = criterio(primeiro(args[i + 1]!));
    out.push((l, k) => f(m[l]?.[k] ?? null));
  }
  return out;
}

function procurar(alvo: Escalar, lista: Escalar[], tipo: number): number {
  if (tipo === 0) {
    const i = lista.findIndex((x) => x !== null && typeof x === typeof alvo && comparar(x, alvo) === 0);
    if (i >= 0) return i;
    return typeof alvo === "string" && /[*?]/.test(alvo) ? lista.findIndex((x) => typeof x === "string" && criterio(alvo)(x)) : -1;
  }
  let achou = -1;
  for (let i = 0; i < lista.length; i++) {
    const x = lista[i]!;
    if (x === null || typeof x !== typeof alvo) continue;
    const k = comparar(x, alvo);
    if (tipo > 0 ? k <= 0 : k >= 0) achou = i;
    else break;
  }
  return achou;
}

const FUNCOES: Record<string, Fn> = {
  SUM: comNum((n) => n.reduce((s, x) => s + x, 0)),
  AVERAGE: comNum((n) => (n.length ? n.reduce((s, x) => s + x, 0) / n.length : E.DIV0)),
  MIN: comNum((n) => (n.length ? Math.min(...n) : 0)),
  MAX: comNum((n) => (n.length ? Math.max(...n) : 0)),
  MEDIAN: comNum((n) => {
    if (!n.length) return E.NUM;
    const s = [...n].sort((a, b) => a - b);
    const m = s.length >> 1;
    return s.length % 2 ? s[m]! : (s[m - 1]! + s[m]!) / 2;
  }),
  COUNT: forte((vs) => vs.reduce<number>((s, v) => s + achatar(v).filter((x) => typeof x === "number").length, 0)),
  COUNTA: forte((vs) => vs.reduce<number>((s, v) => s + achatar(v).filter((x) => x !== null && x !== "").length, 0)),
  COUNTBLANK: forte((vs) => vs.reduce<number>((s, v) => s + achatar(v).filter((x) => x === null || x === "").length, 0)),
  LARGE: forte(([a, k]) => {
    const n = numeros([a ?? null]);
    const i = paraNumero(k ?? null);
    if (ehErro(n)) return n;
    if (ehErro(i)) return i;
    return [...n].sort((x, y) => y - x)[i - 1] ?? E.NUM;
  }),
  SMALL: forte(([a, k]) => {
    const n = numeros([a ?? null]);
    const i = paraNumero(k ?? null);
    if (ehErro(n)) return n;
    if (ehErro(i)) return i;
    return [...n].sort((x, y) => x - y)[i - 1] ?? E.NUM;
  }),
  RANK: forte(([x, ref, ord]) => {
    const v = paraNumero(x ?? null);
    const n = numeros([ref ?? null]);
    if (ehErro(v)) return v;
    if (ehErro(n)) return n;
    if (!n.includes(v)) return E.NA;
    const cresc = ord !== undefined && primeiro(ord) !== null && paraNumero(ord) !== 0;
    return n.filter((y) => (cresc ? y < v : y > v)).length + 1;
  }),
  IF: (a, c) => {
    const t = paraBool(avaliar(a[0] ?? { t: "vazio" }, c));
    if (ehErro(t)) return t;
    if (t) return a[1] ? avaliar(a[1], c) : true;
    return a[2] ? avaliar(a[2], c) : false;
  },
  IFERROR: (a, c) => {
    const v = avaliar(a[0] ?? { t: "vazio" }, c);
    return ehErro(primeiro(v)) ? avaliar(a[1] ?? { t: "vazio" }, c) : v;
  },
  IFS: (a, c) => {
    for (let i = 0; i + 1 < a.length; i += 2) {
      const t = paraBool(avaliar(a[i]!, c));
      if (ehErro(t)) return t;
      if (t) return avaliar(a[i + 1]!, c);
    }
    return E.NA;
  },
  CHOOSE: (a, c) => {
    const i = paraNumero(avaliar(a[0] ?? { t: "vazio" }, c));
    if (ehErro(i)) return i;
    const x = a[Math.trunc(i)];
    return i < 1 || !x ? E.VALUE : avaliar(x, c);
  },
  AND: forte((vs) => {
    let r = true;
    for (const x of vs.flatMap(achatar)) {
      if (x === null || typeof x === "string" && !(semAcento(x) in { TRUE: 1, FALSE: 1, VERDADEIRO: 1, FALSO: 1 })) continue;
      const b = paraBool(x);
      if (ehErro(b)) return b;
      r = r && b;
    }
    return r;
  }),
  OR: forte((vs) => {
    let r = false;
    for (const x of vs.flatMap(achatar)) {
      if (x === null || typeof x === "string" && !(semAcento(x) in { TRUE: 1, FALSE: 1, VERDADEIRO: 1, FALSO: 1 })) continue;
      const b = paraBool(x);
      if (ehErro(b)) return b;
      r = r || b;
    }
    return r;
  }),
  NOT: forte(([a]) => {
    const b = paraBool(a ?? null);
    return ehErro(b) ? b : !b;
  }),
  TRUE: () => true,
  FALSE: () => false,
  ABS: um((x) => Math.abs(x)),
  SQRT: um((x) => (x < 0 ? E.NUM : Math.sqrt(x))),
  EXP: um((x) => Math.exp(x)),
  LN: um((x) => (x <= 0 ? E.NUM : Math.log(x))),
  LOG10: um((x) => (x <= 0 ? E.NUM : Math.log10(x))),
  LOG: forte(([a, b]) => {
    const x = paraNumero(a ?? null);
    const base = b === undefined ? 10 : paraNumero(b);
    if (ehErro(x)) return x;
    if (ehErro(base)) return base;
    return x <= 0 || base <= 0 || base === 1 ? E.NUM : Math.log(x) / Math.log(base);
  }),
  INT: um((x) => Math.floor(x)),
  SIGN: um((x) => Math.sign(x)),
  PI: () => Math.PI,
  MOD: dois((x, y) => (y === 0 ? E.DIV0 : x - y * Math.floor(x / y))),
  POWER: dois((x, y) => Math.pow(x, y)),
  ROUND: forte(([a, d]) => {
    const x = paraNumero(a ?? null);
    const k = paraNumero(d ?? 0);
    return ehErro(x) ? x : ehErro(k) ? k : arred(x, Math.trunc(k), "r");
  }),
  ROUNDUP: forte(([a, d]) => {
    const x = paraNumero(a ?? null);
    const k = paraNumero(d ?? 0);
    return ehErro(x) ? x : ehErro(k) ? k : arred(x, Math.trunc(k), "c");
  }),
  ROUNDDOWN: forte(([a, d]) => {
    const x = paraNumero(a ?? null);
    const k = paraNumero(d ?? 0);
    return ehErro(x) ? x : ehErro(k) ? k : arred(x, Math.trunc(k), "b");
  }),
  TRUNC: forte(([a, d]) => {
    const x = paraNumero(a ?? null);
    const k = paraNumero(d ?? 0);
    return ehErro(x) ? x : ehErro(k) ? k : arred(x, Math.trunc(k), "b");
  }),
  CEILING: dois((x, s) => (s === 0 ? 0 : Math.ceil(x / s - 1e-12) * s)),
  FLOOR: dois((x, s) => (s === 0 ? E.DIV0 : Math.floor(x / s + 1e-12) * s)),
  SUMIF: forte(([r, crit, soma]) => {
    const m = matriz(r ?? null);
    const s = soma === undefined ? m : matriz(soma);
    const f = criterio(primeiro(crit ?? null));
    let t = 0;
    m.forEach((linha, l) => linha.forEach((x, k) => {
      const y = s[l]?.[k];
      if (f(x) && typeof y === "number") t += y;
    }));
    return t;
  }),
  SUMIFS: forte(([soma, ...resto]) => {
    const cs = condicoes(resto, 0);
    if (ehErro(cs)) return cs;
    const s = matriz(soma ?? null);
    let t = 0;
    s.forEach((linha, l) => linha.forEach((y, k) => {
      if (typeof y === "number" && cs.every((f) => f(l, k))) t += y;
    }));
    return t;
  }),
  COUNTIF: forte(([r, crit]) => {
    const f = criterio(primeiro(crit ?? null));
    return achatar(r ?? null).filter(f).length;
  }),
  COUNTIFS: forte((vs) => {
    const cs = condicoes(vs, 0);
    if (ehErro(cs)) return cs;
    const m = matriz(vs[0] ?? null);
    let t = 0;
    m.forEach((linha, l) => linha.forEach((_, k) => { if (cs.every((f) => f(l, k))) t++; }));
    return t;
  }),
  AVERAGEIF: forte(([r, crit, media]) => {
    const m = matriz(r ?? null);
    const s = media === undefined ? m : matriz(media);
    const f = criterio(primeiro(crit ?? null));
    const n: number[] = [];
    m.forEach((linha, l) => linha.forEach((x, k) => {
      const y = s[l]?.[k];
      if (f(x) && typeof y === "number") n.push(y);
    }));
    return n.length ? n.reduce((a, b) => a + b, 0) / n.length : E.DIV0;
  }),
  SUMPRODUCT: forte((vs) => {
    const ms = vs.map(matriz);
    const l0 = ms[0]?.length ?? 0;
    const c0 = ms[0]?.[0]?.length ?? 0;
    if (ms.some((m) => m.length !== l0 || (m[0]?.length ?? 0) !== c0)) return E.VALUE;
    let t = 0;
    for (let l = 0; l < l0; l++) {
      for (let k = 0; k < c0; k++) {
        let p = 1;
        for (const m of ms) {
          const x = m[l]![k]!;
          if (ehErro(x)) return x;
          p *= typeof x === "number" ? x : typeof x === "boolean" ? Number(x) : 0;
        }
        t += p;
      }
    }
    return t;
  }),
  VLOOKUP: forte(([alvo, tab, col, aprox]) => {
    const m = matriz(tab ?? null);
    const k = paraNumero(col ?? null);
    if (ehErro(k)) return k;
    if (k < 1 || k > (m[0]?.length ?? 0)) return E.REF;
    const exato = aprox !== undefined && primeiro(aprox) !== null && paraBool(aprox) === false;
    const i = procurar(primeiro(alvo ?? null), m.map((l) => l[0] ?? null), exato ? 0 : 1);
    return i < 0 ? E.NA : (m[i]![Math.trunc(k) - 1] ?? null);
  }),
  HLOOKUP: forte(([alvo, tab, lin, aprox]) => {
    const m = matriz(tab ?? null);
    const k = paraNumero(lin ?? null);
    if (ehErro(k)) return k;
    if (k < 1 || k > m.length) return E.REF;
    const exato = aprox !== undefined && primeiro(aprox) !== null && paraBool(aprox) === false;
    const i = procurar(primeiro(alvo ?? null), m[0] ?? [], exato ? 0 : 1);
    return i < 0 ? E.NA : (m[Math.trunc(k) - 1]![i] ?? null);
  }),
  XLOOKUP: forte(([alvo, busca, ret, nao]) => {
    const b = achatar(busca ?? null);
    const i = procurar(primeiro(alvo ?? null), b, 0);
    if (i < 0) return nao !== undefined ? nao : E.NA;
    const r = matriz(ret ?? null);
    const vertical = matriz(busca ?? null).length > 1;
    return vertical ? (r[i]?.[0] ?? null) : (r[0]?.[i] ?? null);
  }),
  MATCH: forte(([alvo, lista, tipo]) => {
    const t = tipo === undefined ? 1 : paraNumero(tipo);
    if (ehErro(t)) return t;
    const i = procurar(primeiro(alvo ?? null), achatar(lista ?? null), Math.sign(t));
    return i < 0 ? E.NA : i + 1;
  }),
  INDEX: forte(([tab, l, k]) => {
    const m = matriz(tab ?? null);
    let li = l === undefined ? 0 : paraNumero(l);
    let ci = k === undefined ? 0 : paraNumero(k);
    if (ehErro(li)) return li;
    if (ehErro(ci)) return ci;
    if (m.length === 1 && k === undefined) {
      ci = li;
      li = 1;
    }
    if (li < 0 || ci < 0 || li > m.length || ci > (m[0]?.length ?? 0)) return E.REF;
    if (li === 0 && ci === 0) return m;
    if (li === 0) return m.map((r) => [r[ci - 1] ?? null]);
    if (ci === 0) return [m[li - 1] ?? []];
    return m[li - 1]![ci - 1] ?? null;
  }),
  LEFT: forte(([t, n], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const k = n === undefined ? 1 : paraNumero(n);
    return ehErro(s) ? s : ehErro(k) ? k : k < 0 ? E.VALUE : s.slice(0, Math.trunc(k));
  }),
  RIGHT: forte(([t, n], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const k = n === undefined ? 1 : paraNumero(n);
    return ehErro(s) ? s : ehErro(k) ? k : k < 0 ? E.VALUE : k === 0 ? "" : s.slice(-Math.trunc(k));
  }),
  MID: forte(([t, i, n], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const a = paraNumero(i ?? null);
    const k = paraNumero(n ?? null);
    return ehErro(s) ? s : ehErro(a) ? a : ehErro(k) ? k : a < 1 || k < 0 ? E.VALUE : s.substr(Math.trunc(a) - 1, Math.trunc(k));
  }),
  LEN: texto1((t) => [...t].length),
  UPPER: texto1((t) => t.toUpperCase()),
  LOWER: texto1((t) => t.toLowerCase()),
  PROPER: texto1((t) => t.toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_, a: string, b: string) => a + b.toUpperCase())),
  TRIM: texto1((t) => t.trim().replace(/ +/g, " ")),
  CONCATENATE: forte((vs, c) => {
    let s = "";
    for (const v of vs) {
      const t = paraTextoV(v, c.regiao);
      if (ehErro(t)) return t;
      s += t;
    }
    return s;
  }),
  CONCAT: forte((vs, c) => {
    let s = "";
    for (const x of vs.flatMap(achatar)) {
      const t = paraTextoV(x, c.regiao);
      if (ehErro(t)) return t;
      s += t;
    }
    return s;
  }),
  TEXTJOIN: forte(([sep, ign, ...vs], c) => {
    const d = paraTextoV(sep ?? "", c.regiao);
    if (ehErro(d)) return d;
    const ignora = ign !== undefined && paraBool(ign) === true;
    const partes: string[] = [];
    for (const x of vs.flatMap(achatar)) {
      const t = paraTextoV(x, c.regiao);
      if (ehErro(t)) return t;
      if (!(ignora && t === "")) partes.push(t);
    }
    return partes.join(d);
  }),
  SUBSTITUTE: forte(([t, de, para, n], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const a = paraTextoV(de ?? null, c.regiao);
    const b = paraTextoV(para ?? null, c.regiao);
    if (ehErro(s)) return s;
    if (ehErro(a)) return a;
    if (ehErro(b)) return b;
    if (a === "") return s;
    if (n === undefined) return s.split(a).join(b);
    const k = paraNumero(n);
    if (ehErro(k)) return k;
    let achados = 0;
    let i = -1;
    for (;;) {
      i = s.indexOf(a, i + 1);
      if (i < 0) return s;
      if (++achados === k) return s.slice(0, i) + b + s.slice(i + a.length);
    }
  }),
  REPLACE: forte(([t, i, n, novo], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const a = paraNumero(i ?? null);
    const k = paraNumero(n ?? null);
    const b = paraTextoV(novo ?? null, c.regiao);
    if (ehErro(s)) return s;
    if (ehErro(a)) return a;
    if (ehErro(k)) return k;
    if (ehErro(b)) return b;
    return s.slice(0, Math.trunc(a) - 1) + b + s.slice(Math.trunc(a) - 1 + Math.trunc(k));
  }),
  FIND: forte(([q, t, i], c) => {
    const a = paraTextoV(q ?? null, c.regiao);
    const s = paraTextoV(t ?? null, c.regiao);
    const k = i === undefined ? 1 : paraNumero(i);
    if (ehErro(a)) return a;
    if (ehErro(s)) return s;
    if (ehErro(k)) return k;
    const p = s.indexOf(a, Math.trunc(k) - 1);
    return p < 0 ? E.VALUE : p + 1;
  }),
  SEARCH: forte(([q, t, i], c) => {
    const a = paraTextoV(q ?? null, c.regiao);
    const s = paraTextoV(t ?? null, c.regiao);
    const k = i === undefined ? 1 : paraNumero(i);
    if (ehErro(a)) return a;
    if (ehErro(s)) return s;
    if (ehErro(k)) return k;
    const re = new RegExp(a.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, "."), "i");
    const m = re.exec(s.slice(Math.trunc(k) - 1));
    return m ? m.index + Math.trunc(k) : E.VALUE;
  }),
  REPT: forte(([t, n], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const k = paraNumero(n ?? null);
    return ehErro(s) ? s : ehErro(k) ? k : k < 0 ? E.VALUE : s.repeat(Math.trunc(k));
  }),
  EXACT: forte(([a, b], c) => {
    const x = paraTextoV(a ?? null, c.regiao);
    const y = paraTextoV(b ?? null, c.regiao);
    return ehErro(x) ? x : ehErro(y) ? y : x === y;
  }),
  TEXT: forte(([v, f], c) => {
    const x = primeiro(v ?? null);
    const fmt = paraTextoV(f ?? "", c.regiao);
    if (ehErro(x)) return x;
    if (ehErro(fmt)) return fmt;
    return formatarValor(x, fmt, c.regiao);
  }),
  VALUE: forte(([v]) => paraNumero(v ?? null)),
  ISNUMBER: forte(([v]) => typeof primeiro(v ?? null) === "number"),
  ISTEXT: forte(([v]) => typeof primeiro(v ?? null) === "string"),
  ISBLANK: forte(([v]) => primeiro(v ?? null) === null),
  ISERROR: forte(([v]) => ehErro(primeiro(v ?? null))),
  ISNA: forte(([v]) => {
    const x = primeiro(v ?? null);
    return ehErro(x) && x.codigo === "#N/A";
  }),
  NA: () => E.NA,
  TODAY: (_, c) => serialDeAgora(c.agora, false),
  NOW: (_, c) => serialDeAgora(c.agora, true),
  DATE: forte(([a, m, d]) => {
    const y = paraNumero(a ?? null);
    const mo = paraNumero(m ?? null);
    const di = paraNumero(d ?? null);
    if (ehErro(y)) return y;
    if (ehErro(mo)) return mo;
    if (ehErro(di)) return di;
    const dt = new Date(Date.UTC(Math.trunc(y), Math.trunc(mo) - 1, Math.trunc(di)));
    return serialDeData(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate()) ?? E.NUM;
  }),
  YEAR: um((x) => dataDeSerial(x).getUTCFullYear()),
  MONTH: um((x) => dataDeSerial(x).getUTCMonth() + 1),
  DAY: um((x) => dataDeSerial(x).getUTCDate()),
  WEEKDAY: forte(([a, t]) => {
    const x = paraNumero(a ?? null);
    const tipo = t === undefined ? 1 : paraNumero(t);
    if (ehErro(x)) return x;
    if (ehErro(tipo)) return tipo;
    const d = dataDeSerial(x).getUTCDay();
    return tipo === 2 ? ((d + 6) % 7) + 1 : tipo === 3 ? (d + 6) % 7 : d + 1;
  }),
};

// ------------------------------------------------------------------ recálculo da planilha

export interface OpcoesRecalculo {
  regiao?: Regiao;
  /** Só calcula fórmulas que não têm valor guardado (ao abrir um arquivo): o que já vem calculado do Excel não é tocado. */
  somenteSemValor?: boolean;
  agora?: Date;
}

const valorDaCelula = (cel: Celula | undefined): Escalar => (!cel ? null : cel.erro ? new ErroF(String(cel.valor)) : cel.valor);

/** Recalcula as fórmulas. Funções ainda não suportadas mantêm o valor guardado. Devolve quantas células mudaram. */
export function recalcular(p: Planilha, o: OpcoesRecalculo = {}): number {
  const regiao = o.regiao ?? PT_BR;
  const feito = new Map<string, Escalar>();
  const emCurso = new Set<string>();
  const ctx: Contexto = {
    p, aba: 0, regiao, agora: o.agora ?? new Date(),
    valorDe(ai, l, c) {
      const aba = p.abas[ai];
      const cel = aba?.celulas.get(chave(l, c));
      if (!aba || !cel) return null;
      if (cel.formula === undefined || (o.somenteSemValor && cel.valor !== null)) return valorDaCelula(cel);
      const k = `${ai}:${l},${c}`;
      if (feito.has(k)) return feito.get(k)!;
      if (emCurso.has(k)) return E.REF;
      emCurso.add(k);
      let v: Escalar;
      try {
        const r = avaliar(analisar(cel.formula), { ...ctx, aba: ai });
        v = primeiro(r);
      } catch (e) {
        v = e instanceof NaoSuportada ? valorDaCelula(cel) : E.NAME;
      }
      emCurso.delete(k);
      feito.set(k, v);
      return v;
    },
  };
  let mudou = 0;
  p.abas.forEach((aba, ai) => {
    for (const [k, cel] of aba.celulas) {
      if (cel.formula === undefined) continue;
      if (o.somenteSemValor && cel.valor !== null) continue;
      const [l, c] = k.split(",").map(Number) as [number, number];
      const v = ctx.valorDe(ai, l, c);
      const fmt = p.estilos[cel.estilo]?.formato ?? "General";
      const antes = `${String(cel.valor)}|${cel.texto}|${cel.erro ? 1 : 0}`;
      if (ehErro(v)) {
        cel.valor = v.codigo;
        cel.texto = v.codigo;
        cel.erro = true;
      } else {
        cel.valor = v;
        delete cel.erro;
        cel.texto = formatarValor(v, fmt, regiao);
      }
      if (`${String(cel.valor)}|${cel.texto}|${cel.erro ? 1 : 0}` !== antes) mudou++;
    }
  });
  return mudou;
}

export type { Aba };
