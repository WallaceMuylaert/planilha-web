/** Formatação de valores pelo código de formato do Excel (subconjunto usado na prática). */

export interface Regiao {
  decimal: string;
  milhar: string;
  meses: string[];
  mesesCurtos: string[];
  dias: string[];
  diasCurtos: string[];
  am: string;
  pm: string;
}

export const PT_BR: Regiao = {
  decimal: ",",
  milhar: ".",
  meses: ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"],
  mesesCurtos: ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"],
  dias: ["domingo", "segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado"],
  diasCurtos: ["dom", "seg", "ter", "qua", "qui", "sex", "sáb"],
  am: "AM",
  pm: "PM",
};

export const EN_US: Regiao = {
  decimal: ".",
  milhar: ",",
  meses: ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
  mesesCurtos: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
  dias: ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
  diasCurtos: ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"],
  am: "AM",
  pm: "PM",
};

/** Formatos embutidos do Excel (ids sem definição no arquivo). */
export const FORMATOS_EMBUTIDOS: Record<number, string> = {
  0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
  14: "dd/mm/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "dd/mm/yyyy h:mm",
  37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
  45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss.0", 48: "##0.0E+0", 49: "@",
};

/** Divide em seções por ";" respeitando aspas e colchetes. */
function secoes(codigo: string): string[] {
  const out: string[] = [];
  let atual = "";
  let aspas = false;
  let colchete = false;
  for (let i = 0; i < codigo.length; i++) {
    const c = codigo[i]!;
    if (c === "\\" ) {
      atual += c + (codigo[i + 1] ?? "");
      i++;
      continue;
    }
    if (c === '"') aspas = !aspas;
    else if (!aspas && c === "[") colchete = true;
    else if (!aspas && c === "]") colchete = false;
    if (c === ";" && !aspas && !colchete) {
      out.push(atual);
      atual = "";
    } else atual += c;
  }
  out.push(atual);
  return out;
}

type Token = { t: "lit"; v: string } | { t: "cod"; v: string };

/** Quebra em literais e códigos, tirando condições e cores ([Red], [>100]) e traduzindo [$R$-416] → R$. */
// o mesmo formato se repete em milhares de células: quebra uma vez só (as listas não são alteradas)
const CACHE_TOKENS = new Map<string, Token[]>();
function tokens(secao: string): Token[] {
  let t = CACHE_TOKENS.get(secao);
  if (!t) {
    if (CACHE_TOKENS.size > 2000) CACHE_TOKENS.clear();
    CACHE_TOKENS.set(secao, (t = quebrarTokens(secao)));
  }
  return t;
}

function quebrarTokens(secao: string): Token[] {
  const out: Token[] = [];
  let i = 0;
  const lit = (v: string): void => {
    const u = out[out.length - 1];
    if (u && u.t === "lit") u.v += v;
    else out.push({ t: "lit", v });
  };
  while (i < secao.length) {
    const c = secao[i]!;
    if (c === '"') {
      const fim = secao.indexOf('"', i + 1);
      const f = fim < 0 ? secao.length : fim;
      lit(secao.slice(i + 1, f));
      i = f + 1;
    } else if (c === "\\") {
      lit(secao[i + 1] ?? "");
      i += 2;
    } else if (c === "_") {
      lit(" ");
      i += 2;
    } else if (c === "*") {
      i += 2;
    } else if (c === "[") {
      const fim = secao.indexOf("]", i);
      const f = fim < 0 ? secao.length : fim;
      const dentro = secao.slice(i + 1, f);
      const moeda = /^\$([^-\]]*)/.exec(dentro);
      if (moeda) lit(moeda[1] ?? "");
      else if (/^(h+|m+|s+)$/i.test(dentro)) out.push({ t: "cod", v: `[${dentro.toLowerCase()}]` });
      i = f + 1;
    } else if (/[0#?.,%EeGg/@dmyhsADPa-]/.test(c) || c === "+" ) {
      // Junta códigos consecutivos do mesmo tipo de forma simples: um por caractere, o interpretador agrupa.
      let j = i + 1;
      if (/^(General)/i.test(secao.slice(i))) {
        out.push({ t: "cod", v: "General" });
        i += 7;
        continue;
      }
      if (/^(AM\/PM|A\/P)/i.test(secao.slice(i))) {
        const m = /^(AM\/PM|A\/P)/i.exec(secao.slice(i))![0];
        out.push({ t: "cod", v: m });
        i += m.length;
        continue;
      }
      if (/[dmyhs]/i.test(c)) while (j < secao.length && secao[j]!.toLowerCase() === c.toLowerCase()) j++;
      else if (/[0#?]/.test(c)) while (j < secao.length && /[0#?.,]/.test(secao[j]!)) j++;
      else if (c === "." || c === ",") while (j < secao.length && /[0#?.,]/.test(secao[j]!)) j++;
      else if (/[Ee]/.test(c) && /[+-]/.test(secao[j] ?? "")) {
        j++;
        while (secao[j] === "0") j++;
      }
      out.push({ t: "cod", v: secao.slice(i, j) });
      i = j;
    } else {
      lit(c);
      i++;
    }
  }
  return out;
}

const ehData = (ts: Token[]): boolean => ts.some((t) => t.t === "cod" && /^(\[?[dmyhs]+\]?|AM\/PM|A\/P)$/i.test(t.v));

export function formatoEhData(codigo: string): boolean {
  const s = secoes(codigo)[0] ?? "";
  const ts = tokens(s);
  return ehData(ts) && !ts.some((t) => t.t === "cod" && /[0#?]/.test(t.v));
}

function dataDeSerial(serial: number): Date {
  // 1900 date system, com o "bug" do 29/02/1900 do Excel.
  const dias = serial >= 61 ? serial - 25569 : serial - 25568;
  return new Date(Math.round(dias * 86400000));
}

function pad(n: number, w: number): string {
  return String(n).padStart(w, "0");
}

function formatarData(v: number, ts: Token[], r: Regiao): string {
  const d = dataDeSerial(v);
  const frac = v - Math.floor(v);
  const segs = Math.round(frac * 86400);
  const temAmPm = ts.some((t) => t.t === "cod" && /^(AM\/PM|A\/P)$/i.test(t.v));
  const horas24 = Math.floor(segs / 3600) % 24;
  const horas = temAmPm ? (horas24 % 12 === 0 ? 12 : horas24 % 12) : horas24;
  const min = Math.floor((segs % 3600) / 60);
  const seg = segs % 60;
  const totalH = Math.floor(v * 24);
  const totalM = Math.floor(v * 1440);
  const totalS = Math.round(v * 86400);
  let saida = "";
  for (let i = 0; i < ts.length; i++) {
    const t = ts[i]!;
    if (t.t === "lit") {
      saida += t.v;
      continue;
    }
    const k = t.v.toLowerCase();
    if (k === "[h]") saida += String(totalH);
    else if (k === "[hh]") saida += pad(totalH, 2);
    else if (k === "[m]") saida += String(totalM);
    else if (k === "[mm]") saida += pad(totalM, 2);
    else if (k === "[s]") saida += String(totalS);
    else if (k === "[ss]") saida += pad(totalS, 2);
    else if (/^y+$/.test(k)) saida += k.length <= 2 ? pad(d.getUTCFullYear() % 100, 2) : pad(d.getUTCFullYear(), 4);
    else if (/^d+$/.test(k)) {
      const n = k.length;
      saida += n === 1 ? String(d.getUTCDate()) : n === 2 ? pad(d.getUTCDate(), 2) : n === 3 ? r.diasCurtos[d.getUTCDay()]! : r.dias[d.getUTCDay()]!;
    } else if (/^h+$/.test(k)) saida += k.length === 1 ? String(horas) : pad(horas, 2);
    else if (/^s+$/.test(k)) saida += k.length === 1 ? String(seg) : pad(seg, 2);
    else if (/^m+$/.test(k)) {
      // "m" é minuto se vier logo depois de hora ou logo antes de segundo.
      const ant = [...ts.slice(0, i)].reverse().find((x) => x.t === "cod");
      const dep = ts.slice(i + 1).find((x) => x.t === "cod");
      const minuto = (ant && /^h+$|^\[h+\]$/i.test(ant.v)) || (dep && /^s+$|^\[s+\]$/i.test(dep.v));
      const n = k.length;
      if (minuto) saida += n === 1 ? String(min) : pad(min, 2);
      else saida += n === 1 ? String(d.getUTCMonth() + 1) : n === 2 ? pad(d.getUTCMonth() + 1, 2) : n === 3 ? r.mesesCurtos[d.getUTCMonth()]! : n === 5 ? r.meses[d.getUTCMonth()]!.charAt(0).toUpperCase() : r.meses[d.getUTCMonth()]!;
    } else if (/^(am\/pm|a\/p)$/.test(k)) saida += horas24 < 12 ? (k === "a/p" ? "A" : r.am) : k === "a/p" ? "P" : r.pm;
    else saida += t.v;
  }
  return saida;
}

function agrupar(inteiro: string, milhar: string): string {
  return inteiro.replace(/\B(?=(\d{3})+(?!\d))/g, milhar);
}

function formatarNumero(valor: number, ts: Token[], r: Regiao, mostrarSinal: boolean): string {
  let v = Math.abs(valor);
  for (const t of ts) if (t.t === "cod" && t.v === "%") v *= 100;
  const idx = ts.findIndex((t) => t.t === "cod" && /^[0#?.,]+/.test(t.v));
  const sci = ts.find((t) => t.t === "cod" && /^[Ee][+-]/.test(t.v));
  let corpo = "";
  if (idx < 0) {
    corpo = ts.map((t) => (t.t === "lit" ? t.v : t.v === "%" ? "%" : "")).join("");
  } else {
    const padrao = ts[idx]!.v;
    const [pi = "", pd = ""] = padrao.split(".");
    const casas = pd.replace(/,/g, "").length;
    const milharOn = pi.includes(",") && /[0#?],[0#?]/.test(pi);
    const escala = (pi.match(/,+$/)?.[0].length ?? 0);
    if (!milharOn && escala) v /= 1000 ** escala;
    else if (milharOn && /,+$/.test(pi)) v /= 1000 ** (pi.match(/,+$/)![0].length);
    let texto: string;
    let expo = "";
    if (sci) {
      const e = v === 0 ? 0 : Math.floor(Math.log10(v));
      const dig = (pi.replace(/,/g, "").match(/[0#?]/g) ?? []).length || 1;
      const eng = dig > 1 ? e - ((e % dig) + dig) % dig : e;
      const mant = v / 10 ** eng;
      texto = mant.toFixed(casas);
      expo = `E${eng < 0 ? "-" : sci.v.includes("+") ? "+" : ""}${pad(Math.abs(eng), Math.max(2, sci.v.replace(/[^0]/g, "").length))}`;
    } else texto = v.toFixed(casas);
    let [inteiro = "0", dec = ""] = texto.split(".");
    const obrigInt = (pi.replace(/,/g, "").match(/0/g) ?? []).length;
    const placeInt = (pi.replace(/,/g, "").match(/[0?]/g) ?? []).length;
    if (inteiro === "0" && obrigInt === 0) inteiro = placeInt > 0 ? "" : "";
    inteiro = inteiro.padStart(obrigInt, "0");
    // zeros à direita opcionais (#) somem
    const opcDec = (pd.replace(/,/g, "").match(/#/g) ?? []).length;
    if (opcDec) dec = dec.replace(new RegExp(`0{0,${opcDec}}$`), "");
    if (milharOn) inteiro = agrupar(inteiro, r.milhar);
    texto = inteiro + (dec ? r.decimal + dec : casas > 0 && pd.replace(/,/g, "").includes("0") ? r.decimal : "") + expo;
    corpo = ts.map((t, i) => (i === idx ? texto : t.t === "lit" ? t.v : t.v === "%" ? "%" : "")).join("");
  }
  const zerado = !/[1-9]/.test(corpo);
  return (valor < 0 && mostrarSinal && !zerado ? "-" : "") + corpo;
}

function geral(v: number, r: Regiao): string {
  if (!Number.isFinite(v)) return String(v);
  let s: string;
  if (Math.abs(v) >= 1e11 || (Math.abs(v) < 1e-9 && v !== 0)) s = v.toExponential(5).replace(/\.?0+e/, "E").replace("e", "E").replace(/E([+-])(\d)$/, "E$10$2");
  else s = String(Number(v.toPrecision(11)));
  return s.replace(".", r.decimal);
}

export function formatarValor(valor: number | string | boolean | null, codigo: string, r: Regiao = PT_BR): string {
  if (valor === null) return "";
  if (typeof valor === "boolean") return valor ? "VERDADEIRO" : "FALSO";
  const secs = secoes(codigo || "General");
  if (typeof valor === "string") {
    const sTexto = secs[3] ?? (secs.length === 1 && /@/.test(secs[0] ?? "") ? secs[0] : null);
    if (sTexto && /@/.test(sTexto)) return tokens(sTexto).map((t) => (t.t === "lit" ? t.v : t.v.includes("@") ? valor : "")).join("");
    return valor;
  }
  let secao: string;
  let sinal = true;
  if (secs.length >= 3 && valor === 0) secao = secs[2]!;
  else if (secs.length >= 2 && valor < 0) {
    secao = secs[1]!;
    sinal = false;
  } else secao = secs[0]!;
  const ts = tokens(secao);
  if (ts.length === 1 && ts[0]!.t === "cod" && ts[0]!.v === "General") return (valor < 0 && !sinal ? "-" : "") + geral(valor, r);
  if (ts.some((t) => t.t === "cod" && /^General$/i.test(t.v))) return ts.map((t) => (t.t === "lit" ? t.v : geral(valor, r))).join("");
  if (formatoEhData(secao)) return formatarData(valor, ts, r);
  return formatarNumero(sinal ? valor : -valor, ts, r, sinal);
}

/** Botões "aumentar/diminuir casas decimais": mexe só nos zeros depois da vírgula do primeiro número do formato. */
export function ajustarCasasDecimais(codigo: string, delta: 1 | -1): string {
  if (codigo === "General" || codigo === "") return delta > 0 ? "0.0" : "General";
  const partes = codigo.split(/("[^"]*")/);
  for (let i = 0; i < partes.length; i += 2) {
    const seg = partes[i]!;
    const m = /([#0?][#0?,]*)(?:\.(0*))?/.exec(seg);
    if (!m) continue;
    const casas = m[2]?.length ?? 0;
    const novas = Math.max(0, Math.min(30, casas + delta));
    if (novas === casas) return codigo;
    const troca = `${m[1]}${novas ? `.${"0".repeat(novas)}` : ""}`;
    partes[i] = seg.slice(0, m.index) + troca + seg.slice(m.index + m[0].length);
    return partes.join("");
  }
  return codigo;
}
