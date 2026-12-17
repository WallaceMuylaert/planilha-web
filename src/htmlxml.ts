import { LIMITE_DE_CELULAS } from "./model";
import { Construtor } from "./construir";
import { inferirTipo } from "./csv";
import { serialDeData } from "./datas";
import type { Borda, Estilo, Planilha } from "./model";
import { PT_BR, type Regiao } from "./numfmt";
import { indiceParaColuna } from "./xlsx";
import { attr, decodificar, els, primeiro } from "./xml";

/** Tabelas HTML (o "Excel" que muitos sistemas exportam) e Planilha XML 2003 (SpreadsheetML). */

// ------------------------------------------------------------------ HTML

function textoHtml(h: string): string {
  return decodificar(
    h
      .replace(/<(script|style)[\s\S]*?<\/\1>/gi, "")
      .replace(/<br\s*\/?>/gi, "\n")
      .replace(/<\/(p|div|li)>/gi, "\n")
      .replace(/<[^>]+>/g, "")
      .replace(/&nbsp;/g, " "),
  )
    .replace(/[ \t\r\f]+/g, " ")
    .replace(/ ?\n ?/g, "\n")
    .trim();
}

const atributoHtml = (tag: string, nome: string): string | null => new RegExp(`\\s${nome}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+))`, "i").exec(tag)?.slice(1).find((x) => x !== undefined) ?? null;

export function lerHtml(texto: string, opcoes: { nome?: string; regiao?: Regiao } = {}): Planilha {
  const b = new Construtor(opcoes.regiao ?? PT_BR);
  const aba = b.aba((opcoes.nome ?? "Planilha1").replace(/^.*[\\/]/, "").replace(/\.[^.]*$/, "").slice(0, 31) || "Planilha1");
  const negrito = b.estilo({ negrito: true });
  let l = 0;
  const ocupadas = new Set<string>();
  const larguras: number[] = [];
  const tabelas = [...texto.matchAll(/<table[\s>][\s\S]*?<\/table>/gi)].map((m) => m[0]);
  if (!tabelas.length) throw new Error("O arquivo HTML não tem tabela.");
  for (const t of tabelas) {
    for (const tr of t.matchAll(/<tr[\s>][\s\S]*?(?=<tr[\s>]|<\/table>)/gi)) {
      let c = 0;
      for (const td of tr[0].matchAll(/<(t[dh])(\s[^>]*)?>([\s\S]*?)(?=<t[dh][\s>]|<\/tr>|$)/gi)) {
        while (ocupadas.has(`${l},${c}`)) c++;
        const abre = td[2] ?? "";
        const conteudo = textoHtml(td[3]!.replace(/<\/t[dh]>[\s\S]*$/i, ""));
        const cs = Math.max(1, Number(atributoHtml(abre, "colspan") ?? 1) || 1);
        const rs = Math.max(1, Number(atributoHtml(abre, "rowspan") ?? 1) || 1);
        if (conteudo !== "") {
          const r = /mso-number-format\s*:\s*["']?\\?@/i.test(abre) ? { valor: conteudo } : inferirTipo(conteudo, "pt");
          const est = td[1]!.toLowerCase() === "th" ? negrito : r.formato ? b.estilo({ formato: r.formato }) : 0;
          b.celula(aba, l, c, r.valor, est);
          larguras[c] = Math.max(larguras[c] ?? 0, Math.min(conteudo.length, 60));
        }
        if (cs > 1 || rs > 1) aba.mesclagens.push({ l1: l, c1: c, l2: l + rs - 1, c2: c + cs - 1 });
        for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) if (i || j) ocupadas.add(`${l + i},${c + j}`);
        c += cs;
      }
      l++;
    }
    l++; // uma linha em branco entre tabelas
  }
  larguras.forEach((n, c) => n && aba.largurasColunas.set(c, Math.max(48, Math.min(380, Math.round(n * 7.2 + 16)))));
  return b.planilha;
}

// ------------------------------------------------------------------ XML 2003

const FORMATOS_NOMEADOS: Record<string, string> = {
  "General": "General", "General Number": "General", "General Date": "dd/mm/yyyy hh:mm", "Short Date": "dd/mm/yyyy", "Medium Date": "dd-mmm-yy",
  "Long Date": "dddd, d \"de\" mmmm \"de\" yyyy", "Short Time": "hh:mm", "Medium Time": "hh:mm AM/PM", "Long Time": "hh:mm:ss", "Fixed": "0.00",
  "Standard": "#,##0.00", "Percent": "0.00%", "Scientific": "0.00E+00", "Currency": "\"R$\" #,##0.00", "Euro Currency": "\"€\" #,##0.00",
  "Yes/No": "\"Sim\";\"Sim\";\"Não\"", "True/False": "\"VERDADEIRO\";\"VERDADEIRO\";\"FALSO\"", "On/Off": "\"Ligado\";\"Ligado\";\"Desligado\"", "@": "@",
};

/** R1C1 → A1, a partir da célula da fórmula. */
export function formulaDeR1C1(f: string, l: number, c: number): string {
  const corpo = f.replace(/^=/, "");
  return corpo
    .split(/("(?:[^"]|"")*")/)
    .map((p, i) =>
      i % 2
        ? p
        : p.replace(/(?<![A-Za-z_])R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?![A-Za-z_(])/g, (_, r: string | undefined, k: string | undefined) => {
            const eixo = (v: string | undefined, base: number): [number, boolean] => (v === undefined ? [base, false] : v.startsWith("[") ? [base + Number(v.slice(1, -1)), false] : [Number(v) - 1, true]);
            const [ll, absL] = eixo(r, l);
            const [cc, absC] = eixo(k, c);
            if (ll < 0 || cc < 0) return "#REF!";
            return `${absC ? "$" : ""}${indiceParaColuna(cc)}${absL ? "$" : ""}${ll + 1}`;
          }),
    )
    .join("");
}

export function lerXml2003(texto: string, opcoes: { regiao?: Regiao; maxCelulas?: number } = {}): Planilha {
  const b = new Construtor(opcoes.regiao ?? PT_BR);
  const estilos = new Map<string, number>();
  const bruto = new Map<string, Partial<Estilo>>();
  for (const s of els(primeiro(texto, "Styles")?.miolo ?? "", "Style")) {
    const id = attr(s, "ID");
    if (!id) continue;
    const p: Partial<Estilo> = { ...(bruto.get(attr(s, "Parent") ?? "") ?? {}) };
    const f = primeiro(s.miolo, "Font");
    if (f) {
      if (attr(f, "Bold") === "1") p.negrito = true;
      if (attr(f, "Italic") === "1") p.italico = true;
      if (attr(f, "Underline") && attr(f, "Underline") !== "None") p.sublinhado = true;
      if (attr(f, "StrikeThrough") === "1") p.tachado = true;
      if (attr(f, "Size")) p.tamanho = Number(attr(f, "Size"));
      if (attr(f, "FontName")) p.fonte = attr(f, "FontName")!;
      const cor = attr(f, "Color");
      if (cor && /^#[0-9a-f]{6}$/i.test(cor)) p.cor = cor.toUpperCase();
    }
    const fundo = attr(primeiro(s.miolo, "Interior"), "Color");
    if (fundo && /^#[0-9a-f]{6}$/i.test(fundo) && attr(primeiro(s.miolo, "Interior"), "Pattern") !== "None") p.fundo = fundo.toUpperCase();
    const nf = attr(primeiro(s.miolo, "NumberFormat"), "Format");
    if (nf) p.formato = FORMATOS_NOMEADOS[nf] ?? nf;
    const al = primeiro(s.miolo, "Alignment");
    const h = attr(al, "Horizontal");
    if (h === "Left") p.alinhamentoH = "left";
    else if (h === "Center" || h === "CenterAcrossSelection") p.alinhamentoH = "center";
    else if (h === "Right") p.alinhamentoH = "right";
    else if (h === "Justify") p.alinhamentoH = "justify";
    const v = attr(al, "Vertical");
    if (v === "Top") p.alinhamentoV = "top";
    else if (v === "Center") p.alinhamentoV = "center";
    if (attr(al, "WrapText") === "1") p.quebra = true;
    const bordas: Estilo["bordas"] = {};
    for (const bd of els(primeiro(s.miolo, "Borders")?.miolo ?? "", "Border")) {
      const peso = Number(attr(bd, "Weight") ?? 1);
      const linha = attr(bd, "LineStyle") ?? "Continuous";
      if (linha === "None") continue;
      const x: Borda = { estilo: linha === "Double" ? "double" : linha === "Dash" ? "dashed" : linha === "Dot" ? "dotted" : peso >= 3 ? "thick" : peso === 2 ? "medium" : "thin", cor: (attr(bd, "Color") ?? "#000000").toUpperCase() };
      const lado = ({ Left: "esq", Right: "dir", Top: "cima", Bottom: "baixo" } as const)[attr(bd, "Position") as "Left"];
      if (lado) bordas[lado] = x;
    }
    if (Object.keys(bordas).length) p.bordas = bordas;
    bruto.set(id, p);
    estilos.set(id, b.estilo(p));
  }
  let total = 0;
  const max = opcoes.maxCelulas ?? LIMITE_DE_CELULAS;
  for (const ws of els(texto, "Worksheet")) {
    const aba = b.aba((attr(ws, "Name") ?? "Planilha").slice(0, 31));
    if (/<(?:\w+:)?Visible>Sheet(Very)?Hidden/.test(ws.miolo)) aba.oculta = /SheetVeryHidden/.test(ws.miolo) ? "veryHidden" : "hidden";
    const tabela = primeiro(ws.miolo, "Table");
    if (!tabela) continue;
    if (attr(tabela, "DefaultColumnWidth")) aba.larguraPadrao = Math.round(Number(attr(tabela, "DefaultColumnWidth")) * (96 / 72));
    if (attr(tabela, "DefaultRowHeight")) aba.alturaPadrao = Math.round(Number(attr(tabela, "DefaultRowHeight")) * (96 / 72));
    let c0 = 0;
    for (const col of els(tabela.miolo, "Column")) {
      if (attr(col, "Index")) c0 = Number(attr(col, "Index")) - 1;
      const n = 1 + Number(attr(col, "Span") ?? 0);
      for (let k = 0; k < n; k++, c0++) {
        if (attr(col, "Width")) aba.largurasColunas.set(c0, Math.round(Number(attr(col, "Width")) * (96 / 72)));
        if (attr(col, "Hidden") === "1") aba.ocultaColunas.add(c0);
      }
    }
    let l = 0;
    for (const row of els(tabela.miolo, "Row")) {
      if (attr(row, "Index")) l = Number(attr(row, "Index")) - 1;
      if (attr(row, "Height")) aba.alturasLinhas.set(l, Math.round(Number(attr(row, "Height")) * (96 / 72)));
      if (attr(row, "Hidden") === "1") aba.ocultaLinhas.add(l);
      let c = 0;
      for (const cell of els(row.miolo, "Cell")) {
        if (attr(cell, "Index")) c = Number(attr(cell, "Index")) - 1;
        const est = estilos.get(attr(cell, "StyleID") ?? "") ?? 0;
        const dado = primeiro(cell.miolo, "Data");
        const tipo = attr(dado, "Type");
        const bru = dado ? decodificar(dado.miolo.replace(/<[^>]+>/g, "")) : "";
        let valor: string | number | boolean | null = null;
        let estFinal = est;
        if (tipo === "Number") valor = Number(bru);
        else if (tipo === "Boolean") valor = bru === "1";
        else if (tipo === "DateTime") {
          const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2}))?/.exec(bru);
          const d = m ? serialDeData(Number(m[1]), Number(m[2]), Number(m[3])) : null;
          valor = d === null ? bru : d + (m?.[4] ? (Number(m[4]) * 3600 + Number(m[5]) * 60 + Number(m[6])) / 86400 : 0);
          if (typeof valor === "number" && (b.planilha.estilos[est]?.formato ?? "General") === "General") estFinal = b.estilo({ ...b.planilha.estilos[est], formato: "dd/mm/yyyy" });
        } else if (dado) valor = bru;
        const f = attr(cell, "Formula");
        const ma = Number(attr(cell, "MergeAcross") ?? 0);
        const md = Number(attr(cell, "MergeDown") ?? 0);
        if (ma || md) aba.mesclagens.push({ l1: l, c1: c, l2: l + md, c2: c + ma });
        if (valor !== null || f || est) {
          if (++total > max) {
            aba.cortada = true;
            return b.planilha;
          }
          b.celula(aba, l, c, valor, estFinal, { ...(tipo === "Error" ? { erro: true } : {}), ...(f ? { formula: formulaDeR1C1(f, l, c) } : {}) });
        }
        c += 1 + ma;
      }
      l++;
    }
    const opcoesAba = primeiro(ws.miolo, "WorksheetOptions")?.miolo ?? "";
    if (/<(?:\w+:)?FreezePanes\s*\/>/.test(opcoesAba)) {
      aba.congelarLinhas = Number(/<(?:\w+:)?SplitHorizontal>(\d+)</.exec(opcoesAba)?.[1] ?? 0);
      aba.congelarColunas = Number(/<(?:\w+:)?SplitVertical>(\d+)</.exec(opcoesAba)?.[1] ?? 0);
    }
    if (/<(?:\w+:)?DoNotDisplayGridlines\s*\/>/.test(opcoesAba)) aba.mostrarGrade = false;
  }
  if (!b.planilha.abas.length) throw new Error("O XML não tem planilhas visíveis.");
  return b.planilha;
}
