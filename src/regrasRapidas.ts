import type { EstiloCondicional, Intervalo, RegraCondicional } from "./model";
import { indiceParaColuna } from "./xlsx";

/** As regras prontas do menu "Formatação condicional". */

export type TipoRapido = "maior" | "menor" | "entre" | "igual" | "contem" | "duplicados" | "top10" | "acimaMedia" | "barras" | "escala" | "icones";

export const REALCE: EstiloCondicional = { fundo: "#FFC7CE", cor: "#9C0006" };

/** O que perguntar à pessoa antes de criar a regra (vazio = não precisa). */
export const PERGUNTAS: Record<TipoRapido, string[]> = {
  maior: ["Realçar células maiores que:"],
  menor: ["Realçar células menores que:"],
  entre: ["Realçar células entre (primeiro número):", "e (segundo número):"],
  igual: ["Realçar células iguais a:"],
  contem: ["Realçar células com o texto:"],
  duplicados: [], top10: [], acimaMedia: [], barras: [], escala: [], icones: [],
};

/** Número digitado vira número do arquivo ("1,5" → "1.5"); o resto vira texto entre aspas. */
function operando(texto: string, decimal: string): string {
  const t = texto.trim();
  const limpo = decimal === "," ? t.replace(/\./g, "").replace(",", ".") : t.replace(/,/g, "");
  return limpo !== "" && Number.isFinite(Number(limpo)) ? String(Number(limpo)) : `"${t.replace(/"/g, '""')}"`;
}

export function regraRapida(tipo: TipoRapido, intervalo: Intervalo, respostas: string[], prioridade: number, decimal = ","): RegraCondicional {
  const base = { intervalos: [intervalo], prioridade };
  const celula = `${indiceParaColuna(intervalo.c1)}${intervalo.l1 + 1}`;
  const [a = "", b = ""] = respostas;
  const comparacao = (operador: string, ...formulas: string[]): RegraCondicional => ({ ...base, tipo: "cellIs", operador, formulas, estilo: { ...REALCE } });
  switch (tipo) {
    case "maior": return comparacao("greaterThan", operando(a, decimal));
    case "menor": return comparacao("lessThan", operando(a, decimal));
    case "entre": return comparacao("between", operando(a, decimal), operando(b, decimal));
    case "igual": return comparacao("equal", operando(a, decimal));
    case "contem": return { ...base, tipo: "containsText", operador: "containsText", texto: a, formulas: [`NOT(ISERROR(SEARCH("${a.replace(/"/g, '""')}",${celula})))`], estilo: { ...REALCE } };
    case "duplicados": return { ...base, tipo: "duplicateValues", estilo: { ...REALCE } };
    case "top10": return { ...base, tipo: "top10", rank: 10, percentual: false, inferior: false, estilo: { ...REALCE } };
    case "acimaMedia": return { ...base, tipo: "aboveAverage", acima: true, estilo: { ...REALCE } };
    case "barras": return { ...base, tipo: "dataBar", cfvo: [{ tipo: "min" }, { tipo: "max" }], cores: ["#638EC6"] };
    case "escala": return { ...base, tipo: "colorScale", cfvo: [{ tipo: "min" }, { tipo: "percentile", valor: "50" }, { tipo: "max" }], cores: ["#F8696B", "#FFEB84", "#63BE7B"] };
    case "icones": return { ...base, tipo: "iconSet", icones: "3Arrows", cfvo: [{ tipo: "percent", valor: "0" }, { tipo: "percent", valor: "33" }, { tipo: "percent", valor: "67" }] };
  }
}

