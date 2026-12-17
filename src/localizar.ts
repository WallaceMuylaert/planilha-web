import { mudancaTexto, type Mudanca } from "./edicao";
import { formulaParaTela } from "./formulas";
import { chave, type Aba, type Planilha } from "./model";
import { PT_BR, type Regiao } from "./numfmt";

/** Localizar e substituir na aba. */

export interface OpcoesBusca {
  maiusculas?: boolean;
  celulaInteira?: boolean;
}

export interface Posicionada {
  l: number;
  c: number;
}

const normal = (s: string, o: OpcoesBusca): string => (o.maiusculas ? s : s.toLowerCase());
const bate = (alvo: string, termo: string, o: OpcoesBusca): boolean => (o.celulaInteira ? normal(alvo, o) === normal(termo, o) : normal(alvo, o).includes(normal(termo, o)));

/** O que a pessoa editaria na célula: a fórmula, ou o valor escrito. */
function editavel(aba: Aba, l: number, c: number, regiao: Regiao): string {
  const cel = aba.celulas.get(chave(l, c));
  if (!cel) return "";
  if (cel.formula !== undefined) return `=${formulaParaTela(cel.formula, regiao)}`;
  return typeof cel.valor === "number" ? String(cel.valor).replace(".", regiao.decimal) : cel.texto;
}

/** Células (por linha, depois coluna) em que o texto mostrado ou o digitado contém o termo. */
export function localizar(aba: Aba, termo: string, o: OpcoesBusca = {}, regiao: Regiao = PT_BR): Posicionada[] {
  if (!termo) return [];
  const achadas: Posicionada[] = [];
  for (const [k, cel] of aba.celulas) {
    const [l, c] = k.split(",").map(Number) as [number, number];
    if (aba.ocultaLinhas.has(l) || aba.ocultaColunas.has(c)) continue;
    if (bate(cel.texto, termo, o) || bate(editavel(aba, l, c, regiao), termo, o)) achadas.push({ l, c });
  }
  return achadas.sort((a, b) => a.l - b.l || a.c - b.c);
}

/** Troca o termo dentro do que está digitado nas células. O que só aparece na formatação (R$, %) não é alterado. */
export function mudancasSubstituir(p: Planilha, aba: Aba, onde: Posicionada[], termo: string, por: string, o: OpcoesBusca = {}, regiao: Regiao = PT_BR): Mudanca[] {
  if (!termo) return [];
  const re = new RegExp(termo.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), o.maiusculas ? "g" : "gi");
  const saida: Mudanca[] = [];
  for (const { l, c } of onde) {
    const antes = editavel(aba, l, c, regiao);
    if (!bate(antes, termo, o)) continue;
    const depois = o.celulaInteira ? por : antes.replace(re, () => por);
    if (depois !== antes) saida.push(mudancaTexto(p, aba, l, c, depois, regiao));
  }
  return saida;
}
