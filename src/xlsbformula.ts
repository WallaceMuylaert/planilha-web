import { ERROS } from "./xls";
import { indiceParaColuna } from "./xlsx";

/**
 * Decodifica fórmulas do .xlsb (BIFF12: lista de "ptgs" em notação pós-fixa) para o texto em inglês, sem o "=".
 * Qualquer elemento que não conheçamos (nomes, listas de tabela, matrizes literais, funções fora da tabela)
 * faz a decodificação desistir e devolver null: a célula fica só com o valor salvo. Nunca chuta.
 */

/** [nome, nº fixo de argumentos | -1 = variável]. Só índices conferidos; os demais desistem. */
const FUNCOES: Record<number, [string, number]> = {
  0: ["COUNT", -1], 1: ["IF", -1], 2: ["ISNA", 1], 3: ["ISERROR", 1], 4: ["SUM", -1], 5: ["AVERAGE", -1], 6: ["MIN", -1], 7: ["MAX", -1],
  8: ["ROW", -1], 9: ["COLUMN", -1], 10: ["NA", 0], 15: ["SIN", 1], 16: ["COS", 1], 17: ["TAN", 1], 18: ["ATAN", 1], 19: ["PI", 0],
  20: ["SQRT", 1], 21: ["EXP", 1], 22: ["LN", 1], 23: ["LOG10", 1], 24: ["ABS", 1], 25: ["INT", 1], 26: ["SIGN", 1], 27: ["ROUND", 2],
  28: ["LOOKUP", -1], 29: ["INDEX", -1], 30: ["REPT", 2], 31: ["MID", 3], 32: ["LEN", 1], 33: ["VALUE", 1], 34: ["TRUE", 0], 35: ["FALSE", 0],
  36: ["AND", -1], 37: ["OR", -1], 38: ["NOT", 1], 39: ["MOD", 2], 46: ["VAR", -1], 48: ["TEXT", 2],
  63: ["RAND", 0], 64: ["MATCH", -1], 65: ["DATE", 3], 66: ["TIME", 3], 67: ["DAY", 1], 68: ["MONTH", 1], 69: ["YEAR", 1], 70: ["WEEKDAY", -1],
  71: ["HOUR", 1], 72: ["MINUTE", 1], 73: ["SECOND", 1], 74: ["NOW", 0], 75: ["AREAS", 1], 76: ["ROWS", 1], 77: ["COLUMNS", 1], 78: ["OFFSET", -1],
  82: ["SEARCH", -1], 83: ["TRANSPOSE", 1], 86: ["TYPE", 1], 97: ["ATAN2", 2], 98: ["ASIN", 1], 99: ["ACOS", 1], 100: ["CHOOSE", -1],
  101: ["HLOOKUP", -1], 102: ["VLOOKUP", -1], 105: ["ISREF", 1], 109: ["LOG", -1], 111: ["CHAR", 1], 112: ["LOWER", 1], 113: ["UPPER", 1],
  114: ["PROPER", 1], 115: ["LEFT", -1], 116: ["RIGHT", -1], 117: ["EXACT", 2], 118: ["TRIM", 1], 119: ["REPLACE", 4], 120: ["SUBSTITUTE", -1],
  121: ["CODE", 1], 124: ["FIND", -1], 126: ["ISERR", 1], 127: ["ISTEXT", 1], 128: ["ISNUMBER", 1], 129: ["ISBLANK", 1], 130: ["T", 1], 131: ["N", 1],
  140: ["DATEVALUE", 1], 141: ["TIMEVALUE", 1], 148: ["INDIRECT", -1], 162: ["CLEAN", 1], 169: ["COUNTA", -1], 183: ["PRODUCT", -1],
  184: ["FACT", 1], 190: ["ISNONTEXT", 1], 193: ["STDEVP", -1], 194: ["VARP", -1], 197: ["TRUNC", -1], 198: ["ISLOGICAL", 1],
  212: ["ROUNDUP", 2], 213: ["ROUNDDOWN", 2], 219: ["ADDRESS", -1], 220: ["DAYS360", -1], 221: ["TODAY", 0], 227: ["MEDIAN", -1],
  228: ["SUMPRODUCT", -1], 285: ["FLOOR", 2], 288: ["CEILING", 2], 336: ["CONCATENATE", -1], 344: ["SUBTOTAL", -1], 345: ["SUMIF", -1],
  346: ["COUNTIF", 2], 347: ["COUNTBLANK", 1], 480: ["IFERROR", 2], 481: ["COUNTIFS", -1], 482: ["SUMIFS", -1], 483: ["AVERAGEIF", -1], 484: ["AVERAGEIFS", -1],
};

const OPERADORES: Record<number, string> = { 3: "+", 4: "-", 5: "*", 6: "/", 7: "^", 8: "&", 9: "<", 10: "<=", 11: "=", 12: ">=", 13: ">", 14: "<>" };

export interface ContextoFormula {
  /** Nome da aba pelo índice da referência externa; null se for outra pasta de trabalho. */
  aba(ixti: number): string | null;
  /** Célula-base (linha, coluna) para ponteiros relativos de fórmulas compartilhadas. */
  l: number;
  c: number;
  /** Texto do nome definido de número `i` (1 = primeiro); null se não der para ler. */
  nome?(i: number): string | null;
  /** Formato do .xls (BIFF8): referências menores, texto em bytes e sem funções do usuário. */
  b8?: boolean;
}

class Desiste extends Error {}

const nomeDeAba = (n: string): string => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);


/** Decodifica o rgce de uma fórmula. Devolve null se algo não for reconhecido. */
export function decodificarFormula(rgce: Uint8Array, ctx: ContextoFormula): string | null {
  try {
    return decodificar(rgce, ctx);
  } catch (e) {
    if (e instanceof Desiste || e instanceof RangeError) return null;
    throw e;
  }
}

function decodificar(rgce: Uint8Array, ctx: ContextoFormula): string {
  const d = new DataView(rgce.buffer, rgce.byteOffset, rgce.byteLength);
  const b8 = ctx.b8 === true;
  const MAX_LINHA = b8 ? 65535 : 1048575;
  const MAX_COL = b8 ? 255 : 16383;
  const MASC = b8 ? 0xff : 0x3fff;
  const lin = (o: number): number => (b8 ? d.getUint16(o, true) : d.getUint32(o, true));
  const T = b8 ? 2 : 4; // bytes de uma linha
  const pilha: string[] = [];
  const tira = (): string => {
    const x = pilha.pop();
    if (x === undefined) throw new Desiste();
    return x;
  };
  /** Linha e coluna de uma ref; relativa a `ctx` se for PtgRefN. */
  const celula = (linha: number, col: number, n: boolean): string => {
    const colRel = (col & 0x4000) !== 0;
    const linRel = (col & 0x8000) !== 0;
    let c = col & MASC;
    let l = linha;
    if (n) {
      if (colRel) c = (ctx.c + (c > MASC / 2 ? c - (MASC + 1) : c) + MASC + 1) % (MASC + 1);
      if (linRel) l = ctx.l + (b8 ? (linha << 16) >> 16 : linha | 0);
      if (l < 0 || l > MAX_LINHA) throw new Desiste();
    }
    return `${colRel ? "" : "$"}${indiceParaColuna(c)}${linRel ? "" : "$"}${l + 1}`;
  };
  const prefixo = (ixti: number): string => {
    const nome = ctx.aba(ixti);
    if (nome === null) throw new Desiste();
    return `${nomeDeAba(nome)}!`;
  };
  const area = (o: number, n: boolean): string => {
    const l1 = lin(o);
    const l2 = lin(o + T);
    const c1 = d.getUint16(o + 2 * T, true);
    const c2 = d.getUint16(o + 2 * T + 2, true);
    const abs = !n;
    // coluna ou linha inteira
    if (abs && l1 === 0 && l2 === MAX_LINHA && (c1 & 0xc000) === 0 && (c2 & 0xc000) === 0) return `$${indiceParaColuna(c1 & MASC)}:$${indiceParaColuna(c2 & MASC)}`;
    if (abs && (c1 & MASC) === 0 && (c2 & MASC) === MAX_COL && (c1 & 0x8000) === 0 && (c2 & 0x8000) === 0) return `$${l1 + 1}:$${l2 + 1}`;
    return `${celula(l1, c1, n)}:${celula(l2, c2, n)}`;
  };
  let o = 0;
  while (o < rgce.length) {
    const t = rgce[o++]!;
    const classe = t >= 0x20 ? (t & 0x1f) | 0x20 : t; // ignora a "classe" de valor/referência/matriz
    if (OPERADORES[t]) {
      const b = tira();
      const a = tira();
      pilha.push(`${a}${OPERADORES[t]}${b}`);
      continue;
    }
    switch (classe) {
      case 0x01: // PtgExp: faz parte de uma fórmula compartilhada ou matricial; tratada fora
        throw new Desiste();
      case 0x0f: { const b = tira(); pilha.push(`${tira()} ${b}`); break; }
      case 0x10: { const b = tira(); pilha.push(`${tira()},${b}`); break; }
      case 0x11: { const b = tira(); pilha.push(`${tira()}:${b}`); break; }
      case 0x12: pilha.push(`+${tira()}`); break;
      case 0x13: pilha.push(`-${tira()}`); break;
      case 0x14: pilha.push(`${tira()}%`); break;
      case 0x15: pilha.push(`(${tira()})`); break;
      case 0x16: pilha.push(""); break;
      case 0x17: {
        let s = "";
        if (b8) {
          const n = rgce[o]!;
          const largo = (rgce[o + 1]! & 1) !== 0;
          o += 2;
          for (let i = 0; i < n; i++) s += largo ? String.fromCharCode(d.getUint16(o + i * 2, true)) : String.fromCharCode(rgce[o + i]!);
          o += n * (largo ? 2 : 1);
        } else {
          const n = d.getUint16(o, true);
          o += 2;
          for (let i = 0; i < n; i++) s += String.fromCharCode(d.getUint16(o + i * 2, true));
          o += n * 2;
        }
        pilha.push(`"${s.replace(/"/g, '""')}"`);
        break;
      }
      case 0x19: { // PtgAttr
        const f = rgce[o++] ?? 0;
        if (f & 0x10) { o += 2; pilha.push(`SUM(${tira()})`); } // AttrSum
        else if (f & 0x04) o += 2 + (d.getUint16(o, true) + 1) * 2; // AttrChoose
        else o += 2; // If, Goto, Space, Semi, Baxcel: só ajudam o Excel a calcular
        break;
      }
      case 0x1c: pilha.push(ERROS[rgce[o++]!] ?? "#N/A"); break;
      case 0x1d: pilha.push(rgce[o++] ? "TRUE" : "FALSE"); break;
      case 0x1e: pilha.push(String(d.getUint16(o, true))); o += 2; break;
      case 0x1f: pilha.push(String(d.getFloat64(o, true))); o += 8; break;
      case 0x21: case 0x22: { // PtgFunc, PtgFuncVar
        let n: number;
        let idx: number;
        if (classe === 0x21) {
          idx = d.getUint16(o, true);
          o += 2;
          n = FUNCOES[idx]?.[1] ?? -2;
          if (n < 0) throw new Desiste();
        } else {
          n = rgce[o]! & 0x7f;
          idx = d.getUint16(o + 1, true);
          o += 3;
          if (b8) idx &= 0x7fff;
          else if (idx & 0x8000) throw new Desiste(); // função do usuário
        }
        const f = FUNCOES[idx];
        if (!f) throw new Desiste();
        if (classe === 0x21 && f[1] !== n) throw new Desiste();
        if (pilha.length < n) throw new Desiste();
        const args = pilha.splice(pilha.length - n, n);
        pilha.push(`${f[0]}(${args.join(",")})`);
        break;
      }
      case 0x24: case 0x2c: { // PtgRef, PtgRefN
        pilha.push(celula(lin(o), d.getUint16(o + T, true), classe === 0x2c));
        o += T + 2;
        break;
      }
      case 0x25: case 0x2d: pilha.push(area(o, classe === 0x2d)); o += (2 * T + 4); break; // PtgArea, PtgAreaN
      // PtgMem*, nomes, matrizes literais e listas de tabela: desiste (default)
      case 0x23: { // PtgName: índice (1 = primeiro nome do arquivo)
        const nome = ctx.nome?.(b8 ? d.getUint16(o, true) : d.getUint32(o, true)) ?? null;
        if (nome === null) throw new Desiste();
        o += 4;
        pilha.push(nome);
        break;
      }
      case 0x2a: o += T + 2; pilha.push("#REF!"); break;
      case 0x2b: o += (2 * T + 4); pilha.push("#REF!"); break;
      case 0x3a: case 0x3c: { // PtgRef3d, PtgRefErr3d
        const p = prefixo(d.getUint16(o, true));
        if (classe === 0x3c) { o += T + 4; pilha.push(`${p}#REF!`); } else {
          pilha.push(p + celula(lin(o + 2), d.getUint16(o + 2 + T, true), false));
          o += T + 4;
        }
        break;
      }
      case 0x3b: case 0x3d: { // PtgArea3d, PtgAreaErr3d
        const p = prefixo(d.getUint16(o, true));
        if (classe === 0x3d) { o += 2 + (2 * T + 4); pilha.push(`${p}#REF!`); } else { pilha.push(p + area(o + 2, false)); o += 2 + (2 * T + 4); }
        break;
      }
      default:
        throw new Desiste();
    }
  }
  if (pilha.length !== 1) throw new Desiste();
  return pilha[0]!;
}
