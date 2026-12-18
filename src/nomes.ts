import type { Comando } from "./edicao";
import { analisar, renomearNomeNaFormula } from "./formulas";
import type { Aba, Intervalo, NomeDefinido, Planilha } from "./model";
import { indiceParaColuna } from "./xlsx";

/** Nomes definidos: validar, criar, trocar, excluir, achar o destino e escrever a referência de um intervalo. */

/** Regras do Excel para o nome (sem ser endereço de célula, TRUE/FALSE nem R/C). Devolve o motivo ou null. */
export function erroDoNomeDefinido(nome: string): string | null {
  if (!nome) return "O nome não pode ficar vazio.";
  if (nome.length > 255) return "Use no máximo 255 caracteres.";
  if (!/^[A-Za-zÀ-ÿ_\\][\wÀ-ÿ.\\]*$/.test(nome)) return "Use letras, números, ponto e sublinhado, começando por letra ou sublinhado.";
  if (/^[A-Za-z]{1,3}\d{1,7}$/.test(nome) || /^[RrCc]$/.test(nome) || /^[Rr]\d*[Cc]\d*$/.test(nome)) return "O nome não pode parecer um endereço de célula.";
  if (/^(true|false|verdadeiro|falso)$/i.test(nome)) return "O nome não pode ser VERDADEIRO ou FALSO.";
  return null;
}

/** "'Dados'!$A$1:$B$5" para um intervalo (ou "$A$1" se for uma célula). */
export function refDoIntervalo(aba: Aba, i: Intervalo): string {
  const c = (l: number, k: number): string => `$${indiceParaColuna(k)}$${l + 1}`;
  const alvo = i.l1 === i.l2 && i.c1 === i.c2 ? c(i.l1, i.c1) : `${c(i.l1, i.c1)}:${c(i.l2, i.c2)}`;
  return `'${aba.nome.replace(/'/g, "''")}'!${alvo}`;
}

const mesmo = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** Onde está o nome: na aba (escopo local) ou na pasta de trabalho. */
export function acharNome(p: Planilha, nome: string, aba?: Aba | null): { def: NomeDefinido; dono: Planilha | Aba } | null {
  const l = aba?.nomes?.find((x) => mesmo(x.nome, nome));
  if (aba && l) return { def: l, dono: aba };
  const g = p.nomes?.find((x) => mesmo(x.nome, nome));
  return g ? { def: g, dono: p } : null;
}

/** Cria ou troca um nome. Sem `aba`, vale para a pasta de trabalho toda. Desfazível. */
export function comandoDefinirNome(p: Planilha, nome: string, ref: string, aba: Aba | null = null): Comando {
  const dono: Planilha | Aba = aba ?? p;
  let antes: NomeDefinido[] | undefined;
  return {
    rotulo: "Definir nome",
    fazer() {
      antes = dono.nomes;
      const outros = (antes ?? []).filter((x) => !mesmo(x.nome, nome));
      dono.nomes = [...outros, { nome, ref }];
    },
    desfazer() {
      dono.nomes = antes;
    },
  };
}

export function comandoExcluirNome(p: Planilha, nome: string, aba: Aba | null = null): Comando | null {
  const achado = acharNome(p, nome, aba);
  if (!achado) return null;
  const { dono } = achado;
  let antes: NomeDefinido[] | undefined;
  return {
    rotulo: "Excluir nome",
    fazer() {
      antes = dono.nomes;
      const resto = (antes ?? []).filter((x) => !mesmo(x.nome, nome));
      dono.nomes = resto.length ? resto : undefined;
    },
    desfazer() {
      dono.nomes = antes;
    },
  };
}

/** Motivo de não dar para renomear `de` para `para` (nome inválido, igual a outro do mesmo escopo, ou `de` inexistente). */
export function erroDeRenomear(p: Planilha, de: string, para: string, aba: Aba | null = null): string | null {
  const erro = erroDoNomeDefinido(para);
  if (erro) return erro;
  const dono: Planilha | Aba = aba ?? p;
  if (!(dono.nomes ?? []).some((x) => mesmo(x.nome, de))) return "O nome não existe.";
  if (!mesmo(de, para) && (dono.nomes ?? []).some((x) => mesmo(x.nome, para))) return "Já existe um nome igual.";
  return null;
}

/** Renomeia um nome e as fórmulas que o usam (as de todas as abas, ou só as da aba se o nome é dela). Desfazível. */
export function comandoRenomearNome(p: Planilha, de: string, para: string, aba: Aba | null = null): Comando {
  const dono: Planilha | Aba = aba ?? p;
  let nomesAntes: Array<[Planilha | Aba, NomeDefinido[] | undefined]> = [];
  let celulasAntes: Array<[Aba, Map<string, import("./model").Celula>]> = [];
  return {
    rotulo: "Renomear nome",
    fazer() {
      nomesAntes = [p, ...p.abas].map((d) => [d, d.nomes]);
      celulasAntes = [];
      // as abas que têm um nome local igual enxergam o delas, então um nome global não as alcança
      const alcanca = (a: Aba): boolean => (aba ? a === aba : !(a.nomes ?? []).some((x) => mesmo(x.nome, de)));
      for (const a of p.abas) {
        if (!alcanca(a)) continue;
        let copia: Map<string, import("./model").Celula> | null = null;
        for (const [k, cel] of a.celulas) {
          if (cel.formula === undefined) continue;
          const nova = renomearNomeNaFormula(cel.formula, de, para);
          if (nova === cel.formula) continue;
          copia ??= new Map(a.celulas);
          copia.set(k, { ...cel, formula: nova });
        }
        if (copia) {
          celulasAntes.push([a, a.celulas]);
          a.celulas = copia;
        }
      }
      for (const d of [p, ...p.abas]) if (d.nomes) d.nomes = d.nomes.map((x) => ({ ...x, ref: renomearNomeNaFormula(x.ref, de, para) }));
      dono.nomes = (dono.nomes ?? []).map((x) => (mesmo(x.nome, de) ? { ...x, nome: para } : x));
    },
    desfazer() {
      for (const [d, n] of nomesAntes) d.nomes = n;
      for (const [a, m] of celulasAntes) a.celulas = m;
    },
  };
}

/** Para onde a caixa de nome leva: só nomes que apontam para uma célula ou intervalo de uma aba. */
export function destinoDoNome(p: Planilha, nome: string, abaAtual: Aba | null): { aba: number; intervalo: Intervalo } | null {
  const achado = acharNome(p, nome, abaAtual);
  if (!achado) return null;
  let n;
  try {
    n = analisar(achado.def.ref);
  } catch {
    return null;
  }
  if (n.t !== "ref" && n.t !== "range") return null;
  const nomeAba = n.aba ?? abaAtual?.nome ?? null;
  const ai = nomeAba === null ? -1 : p.abas.findIndex((a) => mesmo(a.nome, nomeAba));
  if (ai < 0) return null;
  const a = n.t === "ref" ? n.p : n.a;
  const b = n.t === "ref" ? n.p : n.b;
  return { aba: ai, intervalo: { l1: Math.min(a.l, b.l), c1: Math.min(a.c, b.c), l2: Math.max(a.l, b.l), c2: Math.max(a.c, b.c) } };
}
