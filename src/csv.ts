import { LIMITE_DE_CELULAS } from "./model";
import { serialDeData } from "./datas";
import { Construtor } from "./construir";
import type { Aba, Planilha } from "./model";
import { EN_US, PT_BR, type Regiao } from "./numfmt";

/** CSV, TSV e TXT: descobre codificação e separador, separa os campos e reconhece números, datas e porcentagens. */

export function decodificarTexto(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes.subarray(2));
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be").decode(bytes.subarray(2));
  const utf8 = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? bytes.subarray(3) : bytes;
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(utf8);
  } catch {
    // arquivo salvo pelo Excel antigo (ANSI): windows-1252
    return decodificar1252(utf8);
  }
}

const SEPARADORES = [";", ",", "\t", "|"] as const;

/** Separa em linhas e campos (aspas duplas, "" dentro de aspas, quebras dentro do campo). `limite` para só olhar o começo. */
export function separarCampos(texto: string, sep: string, limite = Infinity): string[][] {
  const linhas: string[][] = [];
  let linha: string[] = [];
  let campo = "";
  let aspas = false;
  let temCampo = false;
  const n = texto.length;
  for (let i = 0; i < n; i++) {
    const c = texto[i]!;
    if (aspas) {
      if (c === '"') {
        if (texto[i + 1] === '"') {
          campo += '"';
          i++;
        } else aspas = false;
      } else campo += c;
      continue;
    }
    if (c === '"' && campo === "") {
      aspas = true;
      temCampo = true;
    } else if (c === sep) {
      linha.push(campo);
      campo = "";
      temCampo = true;
    } else if (c === "\n" || c === "\r") {
      if (c === "\r" && texto[i + 1] === "\n") i++;
      if (temCampo || campo !== "" || linha.length) {
        linha.push(campo);
        linhas.push(linha);
        if (linhas.length >= limite) return linhas;
      } else linhas.push([]); // linha em branco
      linha = [];
      campo = "";
      temCampo = false;
    } else campo += c;
  }
  if (temCampo || campo !== "" || linha.length) {
    linha.push(campo);
    linhas.push(linha);
  }
  return linhas;
}

export function descobrirSeparador(texto: string): string {
  const dica = /^sep=(.)\r?\n/.exec(texto); // convenção do Excel
  if (dica) return dica[1]!;
  let melhor = ",";
  let pontos = 0;
  for (const sep of SEPARADORES) {
    const linhas = separarCampos(texto.slice(0, 65536), sep, 30).filter((l) => l.length > 0);
    if (!linhas.length) continue;
    const contagem = new Map<number, number>();
    for (const l of linhas) contagem.set(l.length, (contagem.get(l.length) ?? 0) + 1);
    const [colunas, vezes] = [...contagem].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0]!;
    if (colunas < 2) continue;
    const p = (vezes / linhas.length) * 100 + colunas;
    if (p > pontos) {
      pontos = p;
      melhor = sep;
    }
  }
  return melhor;
}

type Estilo = "pt" | "en";
interface Lido {
  valor: number | boolean | string | null;
  formato?: string;
}

const PT_NUM = /^([+-]?)(\d{1,3}(?:\.\d{3})+|\d+)(?:,(\d+))?$/;
const EN_NUM = /^([+-]?)(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?$/;

function fracaoDoDia(h: string, m: string, s?: string): number {
  return (Number(h) * 3600 + Number(m) * 60 + Number(s ?? 0)) / 86400;
}

export function inferirTipo(bruto: string, estilo: Estilo): Lido {
  const t = bruto.trim();
  if (t === "") return { valor: null };
  if (/^(true|verdadeiro)$/i.test(t)) return { valor: true };
  if (/^(false|falso)$/i.test(t)) return { valor: false };

  let corpo = t;
  let moeda = "";
  const m$ = /^(R\$|\$|€|£)\s*(.+)$/.exec(t);
  if (m$) {
    moeda = m$[1]!;
    corpo = m$[2]!;
  }
  let porcento = false;
  if (corpo.endsWith("%")) {
    porcento = true;
    corpo = corpo.slice(0, -1).trim();
  }
  const m = (estilo === "pt" ? PT_NUM : EN_NUM).exec(corpo);
  if (m) {
    const sepMilhar = estilo === "pt" ? "." : ",";
    const inteiro = m[2]!.split(sepMilhar).join("");
    // "0123", CPF e números de processo não são quantidades: o zero à esquerda é preservado
    if (!moeda && !porcento && /^0\d/.test(inteiro) && !m[3]) return { valor: t };
    if (inteiro.length > 15) return { valor: t };
    const n = Number(`${m[1] === "-" ? "-" : ""}${inteiro}${m[3] ? `.${m[3]}` : ""}`);
    const casas = m[3]?.length ?? 0;
    const comMilhar = m[2]!.includes(sepMilhar);
    if (porcento) return { valor: n / 100, formato: casas ? `0.${"0".repeat(casas)}%` : "0%" };
    const base = comMilhar ? `#,##0${casas ? `.${"0".repeat(casas)}` : ""}` : casas ? `0.${"0".repeat(casas)}` : "";
    if (moeda) return { valor: n, formato: `"${moeda}" ${comMilhar || casas ? (casas ? `#,##0.${"0".repeat(casas)}` : "#,##0") : "#,##0"}` };
    return base ? { valor: n, formato: base } : { valor: n };
  }
  if (moeda || porcento) return { valor: t };

  const iso = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
  if (iso) {
    const d = serialDeData(Number(iso[1]), Number(iso[2]), Number(iso[3]));
    if (d !== null) {
      if (iso[4] === undefined) return { valor: d, formato: "yyyy-mm-dd" };
      return { valor: d + fracaoDoDia(iso[4], iso[5]!, iso[6]), formato: iso[6] ? "yyyy-mm-dd hh:mm:ss" : "yyyy-mm-dd hh:mm" };
    }
  }
  const br = /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
  if (br) {
    const [dia, mes] = estilo === "pt" ? [Number(br[1]), Number(br[2])] : [Number(br[2]), Number(br[1])];
    const d = serialDeData(Number(br[3]), mes, dia);
    if (d !== null) {
      const base = estilo === "pt" ? "dd/mm/yyyy" : "mm/dd/yyyy";
      if (br[4] === undefined) return { valor: d, formato: base };
      return { valor: d + fracaoDoDia(br[4], br[5]!, br[6]), formato: `${base} hh:mm${br[6] ? ":ss" : ""}` };
    }
  }
  const hora = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(t);
  if (hora && Number(hora[1]) < 24 && Number(hora[2]) < 60) return { valor: fracaoDoDia(hora[1]!, hora[2]!, hora[3]), formato: hora[3] ? "hh:mm:ss" : "hh:mm" };
  return { valor: t };
}

/** Pelo que os números parecem: vírgula decimal (pt) ou ponto decimal (en). */
function estiloDosNumeros(linhas: string[][], sep: string): Estilo {
  let pt = 0;
  let en = 0;
  for (const l of linhas.slice(0, 500)) {
    for (const c of l) {
      const t = c.trim();
      if (/^[+-]?\d{1,3}(\.\d{3})*,\d+%?$/.test(t)) pt++;
      else if (/^[+-]?\d{1,3}(,\d{3})*\.\d+%?$/.test(t)) en++;
      else if (/^\d{1,2}\/\d{1,2}\/\d{4}/.test(t)) {
        const [a, b] = t.split("/").map(Number) as [number, number];
        if (a > 12) pt++;
        else if (b > 12) en++;
      }
    }
  }
  if (pt !== en) return pt > en ? "pt" : "en";
  return sep === ";" ? "pt" : "en";
}

export interface OpcoesCsv {
  nome?: string;
  separador?: string;
  maxCelulas?: number;
}

export function lerCsv(bytes: Uint8Array | string, opcoes: OpcoesCsv = {}): Planilha {
  const texto = typeof bytes === "string" ? bytes : decodificarTexto(bytes);
  const sep = opcoes.separador ?? (opcoes.nome?.toLowerCase().endsWith(".tsv") ? "\t" : descobrirSeparador(texto));
  const corpo = texto.replace(/^sep=.\r?\n/, "");
  const linhas = separarCampos(corpo, sep);
  while (linhas.length && linhas[linhas.length - 1]!.length === 0) linhas.pop();
  const estilo = estiloDosNumeros(linhas, sep);
  const b = new Construtor(estilo === "pt" ? PT_BR : EN_US);
  const nome = (opcoes.nome ?? "Planilha1").replace(/^.*[\\/]/, "").replace(/\.[^.]*$/, "").replace(/[[\]:*?/\\]/g, " ").trim().slice(0, 31) || "Planilha1";
  const aba = b.aba(nome);
  const larguras: number[] = [];
  const max = opcoes.maxCelulas ?? LIMITE_DE_CELULAS;
  let total = 0;
  for (let l = 0; l < linhas.length; l++) {
    const campos = linhas[l]!;
    for (let c = 0; c < campos.length; c++) {
      const bruto = campos[c]!;
      if (bruto === "") continue;
      if (++total > max) {
        aba.cortada = true;
        return b.planilha;
      }
      const r = inferirTipo(bruto, estilo);
      const est = r.formato ? b.estilo({ formato: r.formato }) : 0;
      b.celula(aba, l, c, r.valor, est);
      if (l < 200) larguras[c] = Math.max(larguras[c] ?? 0, Math.min(bruto.length, 60));
    }
  }
  larguras.forEach((n, c) => {
    if (n) aba.largurasColunas.set(c, Math.max(48, Math.min(380, Math.round(n * 7.2 + 16))));
  });
  return b.planilha;
}

// ------------------------------------------------------------------ gravação

const precisaAspas = (s: string, sep: string): boolean => s.includes(sep) || s.includes('"') || s.includes("\n") || s.includes("\r") || /^\s|\s$/.test(s);

/** CSV com o que a célula mostra, como o Excel grava. UTF-8 com marca de ordem, para o Excel abrir os acentos. */
export function escreverCsv(aba: Aba, regiao: Regiao = PT_BR, separador?: string): Uint8Array {
  const sep = separador ?? (regiao.decimal === "," ? ";" : ",");
  const linhas: string[] = [];
  for (let l = 0; l < aba.linhas; l++) {
    const campos: string[] = [];
    for (let c = 0; c < aba.colunas; c++) {
      const t = aba.celulas.get(`${l},${c}`)?.texto ?? "";
      campos.push(precisaAspas(t, sep) ? `"${t.replace(/"/g, '""')}"` : t);
    }
    linhas.push(campos.join(sep).replace(new RegExp(`${sep === "\t" ? "\\t" : sep}+$`), ""));
  }
  const corpo = new TextEncoder().encode(linhas.join("\r\n") + "\r\n");
  const saida = new Uint8Array(corpo.length + 3);
  saida.set([0xef, 0xbb, 0xbf]);
  saida.set(corpo, 3);
  return saida;
}

// 0x80–0x9F do Windows-1252 (alguns Node sem ICU completo devolvem os códigos de controle no lugar)
const W1252 = "€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008DŽ\u008F\u0090‘’“”•–—˜™š›œ\u009DžŸ";
function decodificar1252(b: Uint8Array): string {
  let s = "";
  for (let i = 0; i < b.length; i += 8192) {
    const parte = b.subarray(i, i + 8192);
    s += String.fromCharCode(...parte).replace(/[\u0080-\u009f]/g, (c) => W1252[c.charCodeAt(0) - 0x80]!);
  }
  return s;
}
