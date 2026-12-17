import { estiloDerivado, type Mudanca } from "./edicao";
import { copiarFormula } from "./formulas";
import { chave, type Aba, type Celula, type Intervalo, type Planilha } from "./model";
import { formatarValor, formatoEhData, PT_BR, type Regiao } from "./numfmt";

/** Alça de preenchimento: continua a série (números, datas, "Item 1", dias, meses) ou repete o que está selecionado. */

export type Sentido = "baixo" | "cima" | "direita" | "esquerda";

const LISTAS = [
  ["domingo", "segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado"],
  ["dom", "seg", "ter", "qua", "qui", "sex", "sáb"],
  ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"],
  ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"],
  ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"],
  ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"],
];

const mod = (a: number, b: number): number => ((a % b) + b) % b;

function capitalizar(modelo: string, s: string): string {
  if (modelo === modelo.toUpperCase()) return s.toUpperCase();
  return modelo[0] === modelo[0]!.toUpperCase() ? s[0]!.toUpperCase() + s.slice(1) : s;
}

/** Dada a sequência de origem, devolve o valor da posição k (0 = primeiro da origem; pode ser negativa); null = repetir. */
function serie(celulas: Array<Celula | undefined>, ehData: boolean): ((k: number) => number | string) | null {
  if (celulas.some((c) => !c || c.formula !== undefined || c.valor === null || c.erro)) return null;
  const v = celulas.map((c) => c!.valor);
  const n = v.length;
  if (v.every((x): x is number => typeof x === "number")) {
    // um número solto se repete; uma data solta avança um dia
    if (n === 1) return ehData ? (k) => v[0]! + k : null;
    const passo = (v[n - 1]! - v[0]!) / (n - 1);
    if (v.some((x, i) => Math.abs(x - (v[0]! + passo * i)) > 1e-9)) return null;
    return (k) => Math.round((v[0]! + passo * k) * 1e10) / 1e10;
  }
  if (!v.every((x): x is string => typeof x === "string")) return null;
  for (const lista of LISTAS) {
    const idx = v.map((x) => lista.indexOf(x.trim().toLowerCase()));
    if (idx.some((i) => i < 0)) continue;
    const passo = n > 1 ? mod(idx[1]! - idx[0]!, lista.length) : 1;
    if (idx.some((x, i) => x !== mod(idx[0]! + passo * i, lista.length))) continue;
    return (k) => capitalizar(v[0]!, lista[mod(idx[0]! + passo * k, lista.length)]!);
  }
  const partes = v.map((x) => /^(.*?)(\d+)$/.exec(x));
  if (partes.every((p) => p && p[1] === partes[0]![1])) {
    const nums = partes.map((p) => Number(p![2]));
    const passo = n > 1 ? nums[1]! - nums[0]! : 1;
    if (nums.some((x, i) => x !== nums[0]! + passo * i)) return null;
    const largura = partes[0]![2]!.startsWith("0") ? partes[0]![2]!.length : 0;
    return (k) => `${partes[0]![1]}${String(Math.abs(nums[0]! + passo * k)).padStart(largura, "0")}`;
  }
  return null;
}

/** Sentido e área nova ao arrastar a alça da seleção `i` até a célula (l, c); null se ainda está dentro da seleção. */
export function areaDaAlca(i: Intervalo, l: number, c: number): { sentido: Sentido; area: Intervalo } | null {
  const baixo = l - i.l2;
  const cima = i.l1 - l;
  const direita = c - i.c2;
  const esquerda = i.c1 - c;
  const maior = Math.max(baixo, cima, direita, esquerda);
  if (maior <= 0) return null;
  if (maior === baixo) return { sentido: "baixo", area: { ...i, l1: i.l2 + 1, l2: l } };
  if (maior === cima) return { sentido: "cima", area: { ...i, l1: l, l2: i.l1 - 1 } };
  if (maior === direita) return { sentido: "direita", area: { ...i, c1: i.c2 + 1, c2: c } };
  return { sentido: "esquerda", area: { ...i, c1: c, c2: i.c1 - 1 } };
}

export function mudancasAutoPreencher(p: Planilha, aba: Aba, origem: Intervalo, destino: { sentido: Sentido; area: Intervalo }, regiao: Regiao = PT_BR): Mudanca[] {
  const { sentido, area } = destino;
  const vertical = sentido === "baixo" || sentido === "cima";
  const saida: Mudanca[] = [];
  const [de, ate] = vertical ? [origem.c1, origem.c2] : [origem.l1, origem.l2];
  const ini = vertical ? origem.l1 : origem.c1;
  const n = (vertical ? origem.l2 : origem.c2) - ini + 1;
  for (let faixa = de; faixa <= ate; faixa++) {
    const em = (pos: number): [number, number] => (vertical ? [pos, faixa] : [faixa, pos]);
    const fonte = Array.from({ length: n }, (_, k) => aba.celulas.get(chave(...em(ini + k))));
    const formato = p.estilos[fonte[0]?.estilo ?? 0]?.formato ?? "General";
    const proximo = serie(fonte, formatoEhData(formato));
    const [a, b] = vertical ? [area.l1, area.l2] : [area.c1, area.c2];
    for (let pos = a; pos <= b; pos++) {
      const k = pos - ini;
      const modelo = fonte[mod(k, n)];
      const [l, c] = em(pos);
      const chaveAlvo = chave(l, c);
      let depois: Celula | undefined;
      if (modelo) {
        const estilo = modelo.estilo || estiloDerivado(p, 0, {});
        depois = { ...modelo, estilo };
        if (modelo.formula !== undefined) {
          const salto = k - mod(k, n);
          depois.formula = copiarFormula(modelo.formula, vertical ? salto : 0, vertical ? 0 : salto);
        } else if (proximo) {
          depois.valor = proximo(k);
          depois.texto = formatarValor(depois.valor, p.estilos[estilo]?.formato ?? "General", regiao);
        }
      }
      saida.push({ aba, chave: chaveAlvo, antes: aba.celulas.get(chaveAlvo), depois });
    }
  }
  return saida;
}
