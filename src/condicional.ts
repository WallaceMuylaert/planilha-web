import { analisar, avaliar, type Contexto, type Nodo } from "./formulas";
import { chave, type Aba, type Cfvo, type EstiloCondicional, type Intervalo, type Planilha, type RegraCondicional } from "./model";
import { PT_BR, type Regiao } from "./numfmt";

/** Formatação condicional: diz o que cada regra muda na aparência de uma célula. */

export interface Efeito extends EstiloCondicional {
  barra?: { fracao: number; cor: string } | undefined;
  icone?: { conjunto: string; nivel: number; total: number } | undefined;
  esconderValor?: boolean | undefined;
}

export type Avaliador = (l: number, c: number) => Efeito | null;

type Escalar = number | string | boolean | null;

interface Estatistica {
  numeros: number[]; // em ordem crescente
  soma: number;
  repeticoes: Map<string, number>;
}

const dentro = (i: Intervalo, l: number, c: number): boolean => l >= i.l1 && l <= i.l2 && c >= i.c1 && c <= i.c2;
const chaveValor = (v: Escalar): string => (typeof v === "string" ? v.toLowerCase() : `${typeof v}:${String(v)}`);

/** Desloca as referências relativas (sem $), como o Excel faz ao aplicar a regra em cada célula. */
function relativo(n: Nodo, dl: number, dc: number): Nodo {
  const ponto = <T extends { l: number; c: number; absL?: boolean; absC?: boolean }>(p: T): T => ({ ...p, l: p.absL ? p.l : p.l + dl, c: p.absC ? p.c : p.c + dc });
  switch (n.t) {
    case "ref": {
      const p = ponto(n.p);
      return p.l < 0 || p.c < 0 ? { t: "err", v: "#REF!" } : { ...n, p };
    }
    case "range": return { ...n, a: ponto(n.a), b: ponto(n.b) };
    case "un": return { ...n, x: relativo(n.x, dl, dc) };
    case "pct": return { ...n, x: relativo(n.x, dl, dc) };
    case "bin": return { ...n, a: relativo(n.a, dl, dc), b: relativo(n.b, dl, dc) };
    case "fn": return { ...n, args: n.args.map((a) => relativo(a, dl, dc)) };
    default: return n;
  }
}

function misturar(a: string, b: string, t: number): string {
  const par = (s: string, i: number): number => parseInt(s.slice(1 + i * 2, 3 + i * 2), 16);
  return `#${[0, 1, 2].map((i) => Math.round(par(a, i) + (par(b, i) - par(a, i)) * t).toString(16).padStart(2, "0")).join("").toUpperCase()}`;
}

function percentil(numeros: number[], p: number): number {
  if (!numeros.length) return 0;
  const i = (Math.min(100, Math.max(0, p)) / 100) * (numeros.length - 1);
  const b = Math.floor(i);
  return numeros[b]! + (numeros[Math.min(b + 1, numeros.length - 1)]! - numeros[b]!) * (i - b);
}

export function criarAvaliador(p: Planilha, abaAtual: number, regiao: Regiao = PT_BR, agora: Date = new Date()): Avaliador {
  const aba: Aba | undefined = p.abas[abaAtual];
  const regras = [...(aba?.condicionais ?? [])].sort((a, b) => a.prioridade - b.prioridade);
  if (!aba || !regras.length) return () => null;

  const contexto: Contexto = {
    p, aba: abaAtual, regiao, agora,
    valorDe(ai, l, c) {
      const cel = p.abas[ai]?.celulas.get(chave(l, c));
      return !cel || cel.erro ? null : cel.valor;
    },
  };
  const arvores = new Map<string, Nodo | null>();
  const calcular = (formula: string, dl: number, dc: number): Escalar => {
    let n = arvores.get(formula);
    if (n === undefined) {
      try {
        n = analisar(formula);
      } catch {
        n = null;
      }
      arvores.set(formula, n);
    }
    if (!n) return null;
    try {
      let v = avaliar(relativo(n, dl, dc), contexto);
      while (Array.isArray(v)) v = v[0]?.[0] ?? null;
      return typeof v === "object" && v !== null ? null : v;
    } catch {
      return null; // função ainda não suportada: a regra não se aplica
    }
  };

  const estatisticas = new Map<RegraCondicional, Estatistica>();
  const estatistica = (r: RegraCondicional): Estatistica => {
    let e = estatisticas.get(r);
    if (e) return e;
    e = { numeros: [], soma: 0, repeticoes: new Map() };
    for (const [k, cel] of aba.celulas) {
      const [l, c] = k.split(",").map(Number) as [number, number];
      if (cel.erro || cel.valor === null || cel.valor === "" || !r.intervalos.some((i) => dentro(i, l, c))) continue;
      const v = cel.valor;
      if (typeof v === "number") {
        e.numeros.push(v);
        e.soma += v;
      }
      e.repeticoes.set(chaveValor(v), (e.repeticoes.get(chaveValor(v)) ?? 0) + 1);
    }
    e.numeros.sort((a, b) => a - b);
    estatisticas.set(r, e);
    return e;
  };

  const limite = (x: Cfvo, e: Estatistica): number => {
    const min = e.numeros[0] ?? 0;
    const max = e.numeros[e.numeros.length - 1] ?? 0;
    const bruto = x.valor === undefined ? 0 : Number.isNaN(Number(x.valor)) ? Number(calcular(x.valor, 0, 0) ?? 0) : Number(x.valor);
    switch (x.tipo) {
      case "min": case "autoMin": return min;
      case "max": case "autoMax": return max;
      case "percent": return min + ((max - min) * bruto) / 100;
      case "percentile": return percentil(e.numeros, bruto);
      default: return bruto;
    }
  };

  const comparar = (a: Escalar, b: Escalar): number => {
    const x = a === null ? (typeof b === "string" ? "" : 0) : a;
    const y = b === null ? (typeof x === "string" ? "" : 0) : b;
    if (typeof x === "number" && typeof y === "number") return x - y;
    if (typeof x === "string" && typeof y === "string") return x.toLowerCase().localeCompare(y.toLowerCase());
    const ordem = (v: Escalar): number => (typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
    return ordem(x) - ordem(y) || Number(x) - Number(y);
  };

  /** null = a regra não vale para a célula. */
  const aplicar = (r: RegraCondicional, l: number, c: number): Efeito | null => {
    const base = r.intervalos[0]!;
    const dl = l - base.l1;
    const dc = c - base.c1;
    const cel = aba.celulas.get(chave(l, c));
    const v: Escalar = cel && !cel.erro ? cel.valor : null;
    const vazia = !cel?.erro && (v === null || (typeof v === "string" && v.trim() === ""));
    const texto = (cel?.texto ?? "").toLowerCase();
    const procurado = (r.texto ?? "").toLowerCase();
    const se = (ok: boolean): Efeito | null => (ok ? { ...(r.estilo ?? {}) } : null);
    switch (r.tipo) {
      case "cellIs": {
        if (cel?.erro) return null;
        const [a, b] = (r.formulas ?? []).map((f) => calcular(f, dl, dc));
        const d = comparar(v, a ?? null);
        switch (r.operador) {
          case "equal": return se(d === 0);
          case "notEqual": return se(d !== 0);
          case "greaterThan": return se(d > 0);
          case "lessThan": return se(d < 0);
          case "greaterThanOrEqual": return se(d >= 0);
          case "lessThanOrEqual": return se(d <= 0);
          case "between": case "notBetween": {
            const [lo, hi] = comparar(a ?? null, b ?? null) <= 0 ? [a ?? null, b ?? null] : [b ?? null, a ?? null];
            const entre = comparar(v, lo) >= 0 && comparar(v, hi) <= 0;
            return se(r.operador === "between" ? entre : !entre);
          }
          default: return null;
        }
      }
      case "containsText": return se(!!procurado && texto.includes(procurado));
      case "notContainsText": return se(!!procurado && !texto.includes(procurado));
      case "beginsWith": return se(!!procurado && texto.startsWith(procurado));
      case "endsWith": return se(!!procurado && texto.endsWith(procurado));
      case "containsBlanks": return se(vazia);
      case "notContainsBlanks": return se(!vazia);
      case "containsErrors": return se(!!cel?.erro);
      case "notContainsErrors": return se(!cel?.erro);
      case "expression": case "timePeriod": {
        const x = calcular(r.formulas?.[0] ?? "", dl, dc);
        return se(x === true || (typeof x === "number" && x !== 0));
      }
      default: break;
    }
    if (vazia || v === null) return null;
    const e = estatistica(r);
    switch (r.tipo) {
      case "duplicateValues": return se((e.repeticoes.get(chaveValor(v)) ?? 0) > 1);
      case "uniqueValues": return se((e.repeticoes.get(chaveValor(v)) ?? 0) === 1);
    }
    if (typeof v !== "number" || !e.numeros.length) return null;
    switch (r.tipo) {
      case "top10": {
        const n = e.numeros.length;
        const k = Math.max(1, Math.min(n, r.percentual ? Math.floor((n * (r.rank ?? 10)) / 100) : (r.rank ?? 10)));
        return se(r.inferior ? v <= e.numeros[k - 1]! : v >= e.numeros[n - k]!);
      }
      case "aboveAverage": {
        const media = e.soma / e.numeros.length;
        const dp = r.desvio ? r.desvio * Math.sqrt(e.numeros.reduce((s, x) => s + (x - media) ** 2, 0) / e.numeros.length) : 0;
        const acima = r.acima !== false;
        const alvo = media + (acima ? dp : -dp);
        return se(r.igual && v === alvo ? true : acima ? v > alvo : v < alvo);
      }
      case "colorScale": {
        const pontos = (r.cfvo ?? []).map((x, i) => ({ n: limite(x, e), cor: r.cores?.[i] ?? "#FFFFFF" }));
        if (pontos.length < 2) return null;
        if (v <= pontos[0]!.n) return { fundo: pontos[0]!.cor };
        for (let i = 1; i < pontos.length; i++) {
          const a = pontos[i - 1]!;
          const b = pontos[i]!;
          if (v <= b.n) return { fundo: misturar(a.cor, b.cor, b.n === a.n ? 1 : (v - a.n) / (b.n - a.n)) };
        }
        return { fundo: pontos[pontos.length - 1]!.cor };
      }
      case "dataBar": {
        const [a, b] = r.cfvo ?? [];
        if (!a || !b) return null;
        const lo = a.tipo === "min" ? Math.min(0, limite(a, e)) : limite(a, e);
        const hi = limite(b, e);
        const t = hi === lo ? 1 : (v - lo) / (hi - lo);
        return { barra: { fracao: Math.max(0, Math.min(1, t)), cor: r.cores?.[0] ?? "#638EC6" }, esconderValor: r.mostrarValor === false };
      }
      case "iconSet": {
        const pontos = r.cfvo ?? [];
        if (!pontos.length) return null;
        let nivel = 0;
        pontos.forEach((x, i) => {
          const n = limite(x, e);
          if (i > 0 && (x.gte === false ? v > n : v >= n)) nivel = i;
        });
        const total = pontos.length;
        return { icone: { conjunto: r.icones ?? "3TrafficLights1", nivel: r.inverter ? total - 1 - nivel : nivel, total }, esconderValor: r.mostrarValor === false };
      }
      default: return null;
    }
  };

  const cache = new Map<string, Efeito | null>();
  return (l, c) => {
    const k = chave(l, c);
    let saida = cache.get(k);
    if (saida !== undefined) return saida;
    saida = null;
    for (const r of regras) {
      if (!r.intervalos.some((i) => dentro(i, l, c))) continue;
      const e = aplicar(r, l, c);
      if (!e) continue;
      // a regra de maior prioridade vence em cada propriedade
      saida = { ...e, ...(saida ?? {}) };
      if (r.pararSeVerdadeiro) break;
    }
    cache.set(k, saida);
    return saida;
  };
}
