/**
 * Quem depende de quem: com isso, editar uma célula recalcula só as fórmulas que a leem
 * (direta ou indiretamente), em vez da planilha inteira.
 */
import type { Aba, Celula, Planilha } from "./model";
import type { Nodo } from "./formulas";

interface RefBruta {
  aba: string | null;
  l1: number;
  c1: number;
  l2: number;
  c2: number;
}
interface DepsBrutas {
  refs: RefBruta[];
  /** Muda sem que nada seja editado (NOW, RAND...) ou não dá para saber do que depende: recalcula sempre. */
  sempre: boolean;
}
interface Ref {
  ai: number;
  l1: number;
  c1: number;
  l2: number;
  c2: number;
}
export interface Entrada {
  cel: Celula;
  ai: number;
  l: number;
  c: number;
  refs: Ref[];
  sempre: boolean;
}
interface Indice {
  entradas: Map<string, Entrada>;
  /** Células lidas uma a uma ("aba,l,c" -> fórmulas que as leem). */
  pontos: Map<string, Set<Entrada>>;
  /** Intervalos, repartidos por coluna ("aba,c"). */
  colunas: Map<string, Set<Entrada>>;
  /** Intervalos largos demais para repartir por coluna. */
  largos: Set<Entrada>;
  sempre: Set<Entrada>;
  /** Tamanho de cada aba na última passada: se mudou por fora, o índice não vale mais. */
  tamanhos: number[];
  nomes: string;
}

const VOLATEIS = new Set(["NOW", "TODAY", "RAND", "RANDBETWEEN", "OFFSET", "INDIRECT"]);
const COLUNAS_POR_FAIXA = 64;
/** Teto de comparações: passou disso, vale mais recalcular tudo. */
const LIMITE_DE_TRABALHO = 3_000_000;

const BRUTAS = new WeakMap<Celula, { f: string; d: DepsBrutas }>();
const INDICES = new WeakMap<Planilha, Indice>();

function coletar(n: Nodo, d: DepsBrutas): void {
  switch (n.t) {
    case "ref":
      d.refs.push({ aba: n.aba, l1: n.p.l, c1: n.p.c, l2: n.p.l, c2: n.p.c });
      break;
    case "range":
      d.refs.push({ aba: n.aba, l1: Math.min(n.a.l, n.b.l), c1: Math.min(n.a.c, n.b.c), l2: Math.max(n.a.l, n.b.l), c2: Math.max(n.a.c, n.b.c) });
      break;
    case "un": case "pct":
      coletar(n.x, d);
      break;
    case "bin":
      coletar(n.a, d);
      coletar(n.b, d);
      break;
    case "fn":
      if (VOLATEIS.has(n.nome)) d.sempre = true;
      for (const a of n.args) coletar(a, d);
      break;
    case "nome":
    case "tabelaRef":
      d.sempre = true; // o intervalo depende do tamanho da tabela
      break;
    default:
  }
}

function brutasDe(cel: Celula, arvore: (f: string) => Nodo): DepsBrutas {
  const guardado = BRUTAS.get(cel);
  if (guardado && guardado.f === cel.formula) return guardado.d;
  const d: DepsBrutas = { refs: [], sempre: false };
  try {
    coletar(arvore(cel.formula!), d);
  } catch {
    d.sempre = true;
  }
  BRUTAS.set(cel, { f: cel.formula!, d });
  return d;
}

const chaveCel = (ai: number, l: number, c: number): string => `${ai},${l},${c}`;
const assinaturaDeNomes = (p: Planilha): string => p.abas.map((a) => a.nome.toLowerCase()).join("\0");

function criarEntrada(p: Planilha, ix: Indice, ai: number, l: number, c: number, cel: Celula, arvore: (f: string) => Nodo): Entrada {
  const b = brutasDe(cel, arvore);
  const refs: Ref[] = [];
  let sempre = b.sempre;
  for (const r of b.refs) {
    const i = r.aba === null ? ai : p.abas.findIndex((a) => a.nome.toLowerCase() === r.aba!.toLowerCase());
    if (i < 0) continue; // aba que não existe: dá #REF!, não depende de nada
    refs.push({ ai: i, l1: r.l1, c1: r.c1, l2: r.l2, c2: r.c2 });
  }
  const e: Entrada = { cel, ai, l, c, refs, sempre };
  ix.entradas.set(chaveCel(ai, l, c), e);
  if (sempre) ix.sempre.add(e);
  for (const r of refs) {
    if (r.l1 === r.l2 && r.c1 === r.c2) {
      const k = chaveCel(r.ai, r.l1, r.c1);
      (ix.pontos.get(k) ?? ix.pontos.set(k, new Set()).get(k)!).add(e);
    } else if (r.c2 - r.c1 >= COLUNAS_POR_FAIXA) ix.largos.add(e);
    else {
      for (let k = r.c1; k <= r.c2; k++) {
        const ch = `${r.ai},${k}`;
        (ix.colunas.get(ch) ?? ix.colunas.set(ch, new Set()).get(ch)!).add(e);
      }
    }
  }
  return e;
}

function removerEntrada(ix: Indice, e: Entrada): void {
  ix.entradas.delete(chaveCel(e.ai, e.l, e.c));
  ix.sempre.delete(e);
  ix.largos.delete(e);
  for (const r of e.refs) {
    if (r.l1 === r.l2 && r.c1 === r.c2) {
      const k = chaveCel(r.ai, r.l1, r.c1);
      const s = ix.pontos.get(k);
      s?.delete(e);
      if (s && !s.size) ix.pontos.delete(k);
    } else if (r.c2 - r.c1 < COLUNAS_POR_FAIXA) {
      for (let k = r.c1; k <= r.c2; k++) {
        const ch = `${r.ai},${k}`;
        const s = ix.colunas.get(ch);
        s?.delete(e);
        if (s && !s.size) ix.colunas.delete(ch);
      }
    }
  }
}

function construir(p: Planilha, arvore: (f: string) => Nodo): Indice {
  const ix: Indice = { entradas: new Map(), pontos: new Map(), colunas: new Map(), largos: new Set(), sempre: new Set(), tamanhos: [], nomes: assinaturaDeNomes(p) };
  p.abas.forEach((aba, ai) => {
    ix.tamanhos.push(aba.celulas.size);
    for (const [k, cel] of aba.celulas) {
      if (cel.formula === undefined) continue;
      const v = k.indexOf(",");
      criarEntrada(p, ix, ai, +k.slice(0, v), +k.slice(v + 1), cel, arvore);
    }
  });
  return ix;
}

/** Esquece o índice (depois de uma mudança que não se sabe quais células atingiu). */
export function esquecerDependencias(p: Planilha): void {
  INDICES.delete(p);
}

export interface Mudadas {
  aba: Aba;
  chaves: Iterable<string>;
}

/**
 * Fórmulas a recalcular depois de mudar `mudadas`: as próprias células mudadas (se tiverem fórmula),
 * as que leem as mudadas, as que leem essas, e assim por diante.
 * Devolve null se não der para saber (ou se for mais barato recalcular tudo).
 */
export function formulasAfetadas(p: Planilha, mudadas: Mudadas[], arvore: (f: string) => Nodo): Entrada[] | null {
  let ix = INDICES.get(p);
  if (ix && (ix.nomes !== assinaturaDeNomes(p) || ix.tamanhos.length !== p.abas.length)) ix = undefined;
  const lista: Array<{ ai: number; l: number; c: number }> = [];
  for (const m of mudadas) {
    const ai = p.abas.indexOf(m.aba);
    if (ai < 0) return null;
    for (const k of m.chaves) {
      const v = k.indexOf(",");
      lista.push({ ai, l: +k.slice(0, v), c: +k.slice(v + 1) });
    }
  }
  // o índice só vale se as abas têm o mesmo tamanho da última passada, a não ser pelas células que acabaram de mudar
  const novos = ix ? [...ix.tamanhos] : [];
  if (!ix) {
    ix = construir(p, arvore);
    INDICES.set(p, ix);
  } else {
    // tira as entradas antigas e põe as novas das células mudadas
    const vistos = new Set<string>();
    for (const { ai, l, c } of lista) {
      const k = chaveCel(ai, l, c);
      if (vistos.has(k)) continue;
      vistos.add(k);
      const velha = ix.entradas.get(k);
      if (velha) removerEntrada(ix, velha);
      const cel = p.abas[ai]!.celulas.get(`${l},${c}`);
      if (cel?.formula !== undefined) criarEntrada(p, ix, ai, l, c, cel, arvore);
    }
    // se alguma aba mudou de tamanho por fora das células informadas, não dá para confiar
    const agora = p.abas.map((a) => a.celulas.size);
    let somaDiferenca = 0;
    for (let i = 0; i < agora.length; i++) somaDiferenca += Math.abs(agora[i]! - novos[i]!);
    if (somaDiferenca > vistos.size) {
      INDICES.delete(p);
      return null;
    }
    ix.tamanhos = agora;
  }
  const sujas = new Set<Entrada>();
  const fila: Array<{ ai: number; l: number; c: number }> = [];
  let trabalho = 0;
  const marcar = (e: Entrada): void => {
    if (sujas.has(e)) return;
    sujas.add(e);
    fila.push({ ai: e.ai, l: e.l, c: e.c });
  };
  for (const { ai, l, c } of lista) {
    const e = ix.entradas.get(chaveCel(ai, l, c));
    if (e) marcar(e);
    else fila.push({ ai, l, c });
  }
  for (const e of ix.sempre) marcar(e);
  const cobre = (e: Entrada, ai: number, l: number, c: number): boolean => {
    for (const r of e.refs) if (r.ai === ai && l >= r.l1 && l <= r.l2 && c >= r.c1 && c <= r.c2) return true;
    return false;
  };
  for (let i = 0; i < fila.length; i++) {
    const { ai, l, c } = fila[i]!;
    for (const e of ix.pontos.get(chaveCel(ai, l, c)) ?? []) marcar(e);
    const col = ix.colunas.get(`${ai},${c}`);
    if (col) {
      trabalho += col.size;
      for (const e of col) if (!sujas.has(e) && cobre(e, ai, l, c)) marcar(e);
    }
    trabalho += ix.largos.size;
    for (const e of ix.largos) if (!sujas.has(e) && cobre(e, ai, l, c)) marcar(e);
    if (trabalho > LIMITE_DE_TRABALHO) return null;
  }
  return [...sujas];
}
