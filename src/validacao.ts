import { analisar, avaliar, deslocarRelativas, type Contexto, type Escalar, type Nodo } from "./formulas";
import { chave, type Aba, type Intervalo, type Planilha, type Valor, type Validacao } from "./model";
import { PT_BR, type Regiao } from "./numfmt";
import { attr, decodificar, els, primeiro } from "./xml";

const escaparXml = (t: string): string => t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Validação de dados: leitura e gravação no .xlsx, lista suspensa e conferência do valor digitado. */

const dentro = (i: Intervalo, l: number, c: number): boolean => l >= i.l1 && l <= i.l2 && c >= i.c1 && c <= i.c2;
const bool = (v: string | null, padrao: boolean): boolean => (v === null ? padrao : v === "1" || v === "true");
const TIPOS = new Set(["list", "whole", "decimal", "date", "time", "textLength", "custom", "any"]);

export function lerValidacoes(xmlAba: string, lerIntervalo: (ref: string) => Intervalo): Validacao[] {
  const bloco = primeiro(xmlAba, "dataValidations");
  if (!bloco) return [];
  const saida: Validacao[] = [];
  for (const e of els(bloco.miolo, "dataValidation")) {
    const intervalos = (attr(e, "sqref") ?? "").split(/\s+/).filter(Boolean).map(lerIntervalo);
    const tipo = attr(e, "type") ?? "any";
    if (!intervalos.length || !TIPOS.has(tipo)) continue;
    const f1 = primeiro(e.miolo, "formula1");
    const f2 = primeiro(e.miolo, "formula2");
    const v: Validacao = {
      intervalos,
      tipo: tipo as Validacao["tipo"],
      permitirVazio: bool(attr(e, "allowBlank"), false),
      mostrarSeta: !bool(attr(e, "showDropDown"), false),
      mostrarErro: bool(attr(e, "showErrorMessage"), false),
      mostrarEntrada: bool(attr(e, "showInputMessage"), false),
    };
    const op = attr(e, "operator");
    if (op && op !== "between") v.operador = op; // "entre" é o padrão: igual com ou sem o atributo
    if (f1) v.formula1 = decodificar(f1.miolo).replace(/^=/, "");
    if (f2) v.formula2 = decodificar(f2.miolo).replace(/^=/, "");
    const estilo = attr(e, "errorStyle");
    if (estilo === "warning" || estilo === "information") v.estiloErro = estilo;
    for (const [a, k] of [["errorTitle", "tituloErro"], ["error", "mensagemErro"], ["promptTitle", "tituloEntrada"], ["prompt", "mensagemEntrada"]] as const) {
      const x = attr(e, a);
      if (x) v[k] = x;
    }
    saida.push(v);
  }
  return saida;
}

export function xmlValidacoes(lista: Validacao[], ref: (i: Intervalo) => string): string {
  if (!lista.length) return "";
  const itens = lista.map((v) => {
    const a: string[] = [];
    if (v.tipo !== "any") a.push(`type="${v.tipo}"`);
    if (v.estiloErro && v.estiloErro !== "stop") a.push(`errorStyle="${v.estiloErro}"`);
    if (v.operador && v.operador !== "between") a.push(`operator="${v.operador}"`);
    if (v.permitirVazio) a.push('allowBlank="1"');
    if (!v.mostrarSeta) a.push('showDropDown="1"');
    if (v.mostrarEntrada) a.push('showInputMessage="1"');
    if (v.mostrarErro) a.push('showErrorMessage="1"');
    for (const [k, n] of [["tituloErro", "errorTitle"], ["mensagemErro", "error"], ["tituloEntrada", "promptTitle"], ["mensagemEntrada", "prompt"]] as const) {
      if (v[k]) a.push(`${n}="${escaparXml(v[k]!)}"`);
    }
    a.push(`sqref="${v.intervalos.map(ref).join(" ")}"`);
    const f = (v.formula1 !== undefined ? `<formula1>${escaparXml(v.formula1)}</formula1>` : "") + (v.formula2 !== undefined ? `<formula2>${escaparXml(v.formula2)}</formula2>` : "");
    return `<dataValidation ${a.join(" ")}>${f}</dataValidation>`;
  });
  return `<dataValidations count="${lista.length}">${itens.join("")}</dataValidations>`;
}

/** A validação que vale para a célula (a última definida, como no Excel), ou null. */
export function validacaoDaCelula(aba: Aba | undefined, l: number, c: number): Validacao | null {
  const lista = aba?.validacoes;
  if (!lista) return null;
  for (let i = lista.length - 1; i >= 0; i--) if (lista[i]!.intervalos.some((x) => dentro(x, l, c))) return lista[i]!;
  return null;
}

/** Itens de uma lista escrita direto na regra: `"Sim,Não"` → ["Sim", "Não"]. */
export function itensLiterais(formula: string): string[] | null {
  const m = /^"([\s\S]*)"$/.exec(formula.trim());
  return m ? m[1]!.replace(/""/g, '"').split(",").map((x) => x.trim()).filter((x) => x !== "") : null;
}

/** `novo`: o valor que está sendo digitado, visto pela fórmula como se já estivesse na célula. */
function contexto(p: Planilha, abaAtual: number, regiao: Regiao, novo?: { l: number; c: number; valor: Valor }): Contexto {
  return {
    p, aba: abaAtual, regiao, agora: new Date(),
    valorDe(ai, l, c) {
      if (novo && ai === abaAtual && l === novo.l && c === novo.c) return novo.valor;
      const cel = p.abas[ai]?.celulas.get(chave(l, c));
      return !cel || cel.erro ? null : cel.valor;
    },
  };
}

/** Avalia a fórmula da regra como se estivesse na célula (l, c): referências relativas andam junto. */
function calcular(p: Planilha, abaAtual: number, v: Validacao, formula: string, l: number, c: number, regiao: Regiao, novo?: Valor): Escalar | Escalar[][] {
  let n: Nodo;
  try {
    n = analisar(formula);
  } catch {
    return null;
  }
  const base = v.intervalos.find((i) => dentro(i, l, c)) ?? v.intervalos[0]!;
  try {
    return avaliar(deslocarRelativas(n, l - base.l1, c - base.c1), contexto(p, abaAtual, regiao, novo === undefined ? undefined : { l, c, valor: novo }));
  } catch {
    return null;
  }
}

const textoDe = (x: Escalar): string => (x === null ? "" : typeof x === "object" ? "" : typeof x === "boolean" ? (x ? "VERDADEIRO" : "FALSO") : String(x));

/** Opções da lista suspensa, na ordem, sem vazios nem repetidos. */
export function opcoesDaLista(p: Planilha, abaAtual: number, v: Validacao, l: number, c: number, regiao: Regiao = PT_BR): string[] {
  if (v.tipo !== "list" || !v.formula1) return [];
  const literais = itensLiterais(v.formula1);
  if (literais) return [...new Set(literais)];
  const r = calcular(p, abaAtual, v, v.formula1, l, c, regiao);
  const valores = Array.isArray(r) ? r.flat() : [r];
  return [...new Set(valores.map(textoDe).filter((t) => t !== ""))];
}

const numero = (x: Escalar | Escalar[][]): number | null => {
  const y = Array.isArray(x) ? (x[0]?.[0] ?? null) : x;
  if (typeof y === "number") return y;
  if (typeof y === "string" && y.trim() !== "" && Number.isFinite(Number(y))) return Number(y);
  return null;
};

function comparar(op: string | undefined, x: number, a: number | null, b: number | null): boolean {
  if (a === null) return true; // regra sem limite que dê para ler: não bloqueia
  switch (op ?? "between") {
    case "between": return b === null || (x >= Math.min(a, b) && x <= Math.max(a, b));
    case "notBetween": return b === null || x < Math.min(a, b) || x > Math.max(a, b);
    case "equal": return x === a;
    case "notEqual": return x !== a;
    case "greaterThan": return x > a;
    case "lessThan": return x < a;
    case "greaterThanOrEqual": return x >= a;
    case "lessThanOrEqual": return x <= a;
    default: return true;
  }
}

/** O valor pode entrar na célula? (fórmula sempre passa: o Excel também só confere o que é digitado). */
export function valorValido(p: Planilha, abaAtual: number, v: Validacao, l: number, c: number, valor: Valor, regiao: Regiao = PT_BR): boolean {
  // apagar o conteúdo sempre pode (o Excel também deixa)
  if (valor === null || valor === "") return true;
  switch (v.tipo) {
    case "any":
      return true;
    case "list": {
      const opcoes = opcoesDaLista(p, abaAtual, v, l, c, regiao);
      if (!opcoes.length) return true;
      const t = textoDe(valor).toLocaleLowerCase("pt-BR");
      return opcoes.some((o) => o.toLocaleLowerCase("pt-BR") === t || (typeof valor === "number" && Number(o.replace(",", ".")) === valor));
    }
    case "custom": {
      if (!v.formula1) return true;
      const r = calcular(p, abaAtual, v, v.formula1, l, c, regiao, valor);
      const y = Array.isArray(r) ? (r[0]?.[0] ?? null) : r;
      return y === true || (typeof y === "number" && y !== 0);
    }
    case "textLength":
      return comparar(v.operador, textoDe(valor).length, lim(v.formula1), lim(v.formula2));
    default: {
      if (typeof valor !== "number") return false;
      if (v.tipo === "whole" && !Number.isInteger(valor)) return false;
      if (v.tipo === "time" && (valor < 0 || valor >= 1)) return false;
      return comparar(v.operador, valor, lim(v.formula1), lim(v.formula2));
    }
  }
  function lim(f: string | undefined): number | null {
    return f === undefined ? null : numero(calcular(p, abaAtual, v, f, l, c, regiao));
  }
}

/** Texto da mensagem de erro (a do arquivo, ou uma explicação em português). */
export function mensagemDeErro(v: Validacao): string {
  if (v.mensagemErro) return v.mensagemErro;
  const limites = [v.formula1, v.formula2].filter((x): x is string => x !== undefined).join(" e ");
  const oque: Record<string, string> = {
    list: "um dos itens da lista",
    whole: "um número inteiro",
    decimal: "um número",
    date: "uma data",
    time: "uma hora",
    textLength: "um texto com o tamanho permitido",
    custom: "um valor que atenda à regra",
  };
  const ops: Record<string, string> = {
    between: "entre", notBetween: "fora de", equal: "igual a", notEqual: "diferente de",
    greaterThan: "maior que", lessThan: "menor que", greaterThanOrEqual: "maior ou igual a", lessThanOrEqual: "menor ou igual a",
  };
  const faixa = v.tipo !== "list" && v.tipo !== "custom" && limites ? ` ${ops[v.operador ?? "between"] ?? ""} ${limites}` : "";
  return `Esta célula aceita só ${oque[v.tipo] ?? "valores permitidos"}${faixa}.`;
}
