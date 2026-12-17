import { chave, type Aba, type Filtro, type Intervalo } from "./model";

/** Filtro de linhas, como o do Excel: esconde as linhas cujo texto não está marcado. */

export const textoDoFiltro = (aba: Aba, l: number, c: number): string => aba.celulas.get(chave(l, c))?.texto ?? "";

/** Valores distintos de uma coluna do filtro, na ordem de exibição (números, textos, vazio por último). */
export function valoresDaColuna(aba: Aba, f: Filtro, c: number): string[] {
  const vistos = new Map<string, unknown>();
  for (let l = f.intervalo.l1 + 1; l <= f.intervalo.l2; l++) {
    // só o que as OUTRAS colunas deixam passar, como no Excel
    if (!passa(aba, f, l, c)) continue;
    const t = textoDoFiltro(aba, l, c);
    if (!vistos.has(t)) vistos.set(t, aba.celulas.get(chave(l, c))?.valor ?? null);
  }
  return [...vistos.keys()].sort((a, b) => {
    if (a === "" || b === "") return a === "" ? 1 : -1;
    const x = vistos.get(a);
    const y = vistos.get(b);
    if (typeof x === "number" && typeof y === "number") return x - y;
    return a.localeCompare(b, undefined, { numeric: true });
  });
}

function passa(aba: Aba, f: Filtro, l: number, ignorar = -1): boolean {
  for (const [c, visiveis] of f.colunas) if (c !== ignorar && !visiveis.has(textoDoFiltro(aba, l, c))) return false;
  return true;
}

/** Esconde e mostra as linhas do intervalo conforme o filtro. */
export function aplicarFiltro(aba: Aba, f: Filtro): void {
  for (let l = f.intervalo.l1 + 1; l <= f.intervalo.l2; l++) {
    if (passa(aba, f, l)) aba.ocultaLinhas.delete(l);
    else aba.ocultaLinhas.add(l);
  }
}

export function mostrarTudo(aba: Aba, f: Filtro): void {
  for (let l = f.intervalo.l1 + 1; l <= f.intervalo.l2; l++) aba.ocultaLinhas.delete(l);
}

export function deslocarFiltro(f: Filtro, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir"): Filtro | undefined {
  const i = f.intervalo;
  const [ini, fim] = eixo === "l" ? [i.l1, i.l2] : [i.c1, i.c2];
  const ni = modo === "inserir" ? (ini >= em ? ini + n : ini) : ini < em ? ini : ini >= em + n ? ini - n : em;
  const nf = modo === "inserir" ? (fim >= em ? fim + n : fim) : fim < em ? fim : fim >= em + n ? fim - n : em - 1;
  // excluiu o cabeçalho ou a tabela toda: o filtro deixa de existir
  if (nf < ni || (eixo === "l" && modo === "excluir" && i.l1 >= em && i.l1 < em + n)) return undefined;
  const intervalo: Intervalo = eixo === "l" ? { ...i, l1: ni, l2: nf } : { ...i, c1: ni, c2: nf };
  const colunas = new Map<number, Set<string>>();
  for (const [c, v] of f.colunas) {
    if (eixo === "l") colunas.set(c, v);
    else if (modo === "inserir") colunas.set(c >= em ? c + n : c, v);
    else if (c < em || c >= em + n) colunas.set(c < em ? c : c - n, v);
  }
  return { ...f, intervalo, colunas };
}
