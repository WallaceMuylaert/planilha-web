import { LIMITE_DE_CELULAS } from "./model";
import { strFromU8, unzipSync } from "fflate";
import { Construtor } from "./construir";
import { serialDeData } from "./datas";
import type { Aba, Borda, Estilo, Planilha } from "./model";
import { PT_BR, type Regiao } from "./numfmt";
import { attr, decodificar, els, primeiro } from "./xml";

/** Leitor de .ods (OpenDocument Planilha, do LibreOffice e outros): valores, fórmulas, estilos, formatos, mesclagens, tamanhos e painéis. */

export interface OpcoesOds {
  regiao?: Regiao;
  maxCelulas?: number;
}

const PX_CM = 96 / 2.54;

function comprimento(v: string | null): number | null {
  const m = /^(-?[\d.]+)\s*(cm|mm|in|pt|px)$/.exec((v ?? "").trim());
  if (!m) return null;
  const n = Number(m[1]);
  return Math.round(n * (m[2] === "cm" ? PX_CM : m[2] === "mm" ? PX_CM / 10 : m[2] === "in" ? 96 : m[2] === "pt" ? 96 / 72 : 1));
}

// ------------------------------------------------------------------ formatos numéricos

const literal = (t: string): string => (/^[\s/:.,-]*$/.test(t) ? t.replace(/ /g, "\\ ") : `"${t.replace(/"/g, "")}"`);

function codigoDoFormato(tag: string, miolo: string): string {
  let saida = "";
  const re = /<number:([\w-]+)((?:\s[^>]*?)?)(?:\/>|>([\s\S]*?)<\/number:\1>)/g;
  for (const m of miolo.matchAll(re)) {
    const nome = m[1]!;
    const el = { attrs: m[2] ?? "", miolo: m[3] ?? "" };
    const longo = attr(el, "style") === "long";
    switch (nome) {
      case "number": {
        const casas = Number(attr(el, "decimal-places") ?? 0);
        const minimo = Number(attr(el, "min-integer-digits") ?? 1);
        const inteiro = attr(el, "grouping") === "true" ? "#,##0" : "0".repeat(Math.max(1, minimo));
        saida += casas ? `${inteiro}.${"0".repeat(casas)}` : inteiro;
        break;
      }
      case "scientific-number": saida += `0${Number(attr(el, "decimal-places") ?? 0) ? `.${"0".repeat(Number(attr(el, "decimal-places")))}` : ""}E+00`; break;
      case "fraction": saida += "# ?/?"; break;
      case "text": {
        const t = decodificar(el.miolo);
        saida += tag === "percentage-style" && t.trim() === "%" ? "%" : literal(t);
        break;
      }
      case "currency-symbol": saida += `"${decodificar(el.miolo).replace(/"/g, "")}"`; break;
      case "day": saida += longo ? "dd" : "d"; break;
      case "month": saida += attr(el, "textual") === "true" ? (longo ? "mmmm" : "mmm") : longo ? "mm" : "m"; break;
      case "year": saida += longo ? "yyyy" : "yy"; break;
      case "day-of-week": saida += longo ? "dddd" : "ddd"; break;
      case "hours": saida += longo ? "hh" : "h"; break;
      case "minutes": saida += longo ? "mm" : "m"; break;
      case "seconds": saida += longo ? "ss" : "s"; break;
      case "am-pm": saida += "AM/PM"; break;
      default: break;
    }
  }
  return saida || "General";
}

function lerFormatos(xml: string): Map<string, string> {
  const mapa = new Map<string, string>();
  for (const tag of ["number-style", "percentage-style", "currency-style", "date-style", "time-style"]) {
    const re = new RegExp(`<number:${tag}(\\s[^>]*?)?>([\\s\\S]*?)</number:${tag}>`, "g");
    for (const m of xml.matchAll(re)) {
      const nome = attr({ attrs: m[1] ?? "", miolo: "" }, "name");
      if (nome) mapa.set(nome, codigoDoFormato(tag, m[2] ?? ""));
    }
  }
  return mapa;
}

// ------------------------------------------------------------------ estilos de célula

interface EstiloOds {
  parcial: Partial<Estilo>;
  dados: string | null;
  pai: string | null;
}

function borda(v: string | null): Borda | undefined {
  if (!v || v === "none") return undefined;
  const largura = comprimento(v.split(/\s+/)[0] ?? null) ?? 1;
  const tipo = /double/.test(v) ? "double" : /dashed/.test(v) ? "dashed" : /dotted/.test(v) ? "dotted" : largura <= 1.5 ? "thin" : largura <= 3 ? "medium" : "thick";
  const cor = /#[0-9a-fA-F]{6}/.exec(v)?.[0] ?? "#000000";
  return { estilo: tipo, cor: cor.toUpperCase() };
}

function lerEstilosDeCelula(xml: string): Map<string, EstiloOds> {
  const mapa = new Map<string, EstiloOds>();
  for (const s of els(xml, "style")) {
    if (attr(s, "family") !== "table-cell") continue;
    const nome = attr(s, "name");
    if (!nome) continue;
    const p: Partial<Estilo> = {};
    const t = primeiro(s.miolo, "text-properties");
    if (t) {
      if (attr(t, "font-weight") === "bold") p.negrito = true;
      if (attr(t, "font-style") === "italic") p.italico = true;
      const u = attr(t, "text-underline-style");
      if (u && u !== "none") p.sublinhado = true;
      const r = attr(t, "text-line-through-style");
      if (r && r !== "none") p.tachado = true;
      const cor = attr(t, "color");
      if (cor && /^#[0-9a-fA-F]{6}$/.test(cor)) p.cor = cor.toUpperCase();
      const tam = /^([\d.]+)pt$/.exec(attr(t, "font-size") ?? "");
      if (tam) p.tamanho = Number(tam[1]);
      const fonte = attr(t, "font-name") ?? attr(t, "font-family");
      if (fonte) p.fonte = fonte.replace(/['"]/g, "");
    }
    const c = primeiro(s.miolo, "table-cell-properties");
    if (c) {
      const fundo = attr(c, "background-color");
      if (fundo && /^#[0-9a-fA-F]{6}$/.test(fundo)) p.fundo = fundo.toUpperCase();
      if (attr(c, "wrap-option") === "wrap") p.quebra = true;
      const v = attr(c, "vertical-align");
      if (v === "top") p.alinhamentoV = "top";
      else if (v === "middle") p.alinhamentoV = "center";
      else if (v === "bottom") p.alinhamentoV = "bottom";
      const todas = borda(attr(c, "border"));
      const bordas: Estilo["bordas"] = {};
      for (const [k, lado] of [["border-left", "esq"], ["border-right", "dir"], ["border-top", "cima"], ["border-bottom", "baixo"]] as const) {
        const b = borda(attr(c, k)) ?? todas;
        if (b) bordas[lado] = b;
      }
      if (Object.keys(bordas).length) p.bordas = bordas;
    }
    const par = primeiro(s.miolo, "paragraph-properties");
    const alinh = attr(par, "text-align");
    if (alinh === "center") p.alinhamentoH = "center";
    else if (alinh === "end" || alinh === "right") p.alinhamentoH = "right";
    else if (alinh === "start" || alinh === "left") p.alinhamentoH = "left";
    else if (alinh === "justify") p.alinhamentoH = "justify";
    mapa.set(nome, { parcial: p, dados: attr(s, "data-style-name"), pai: attr(s, "parent-style-name") });
  }
  return mapa;
}

// ------------------------------------------------------------------ fórmulas (OpenFormula → Excel)

const REF_ODS = /\[(?:(\$?)('(?:[^']|'')+'|[^\].:\s]+))?\.(\$?[A-Z]{1,3}\$?\d+)(?::(?:\$?(?:'(?:[^']|'')+'|[^\].:\s]+))?\.(\$?[A-Z]{1,3}\$?\d+))?\]/g;

export function formulaDeOds(f: string): string | null {
  let t = f.trim().replace(/^of:/i, "").replace(/^oooc:/i, "");
  if (!t.startsWith("=")) return null;
  t = t.slice(1);
  let saida = "";
  // percorre fora das aspas: referências entre [] e ';' viram o formato do Excel
  const partes = t.split(/("(?:[^"]|"")*")/);
  for (const [i, p] of partes.entries()) {
    if (i % 2) {
      saida += p;
      continue;
    }
    saida += p
      .replace(REF_ODS, (_, _c, aba: string | undefined, a: string, b: string | undefined) => {
        const nome = aba ? (aba.startsWith("'") ? aba : /^[A-Za-z_]\w*$/.test(aba) ? aba : `'${aba}'`) : "";
        return `${nome ? `${nome}!` : ""}${a}${b ? `:${b}` : ""}`;
      })
      .replace(/;/g, ",");
  }
  return saida;
}

// ------------------------------------------------------------------ texto da célula

function textoDaCelula(miolo: string): string {
  const limpo = miolo.replace(/<office:annotation[\s\S]*?<\/office:annotation>/g, "");
  return els(limpo, "p")
    .map((p) =>
      decodificar(
        p.miolo
          .replace(/<text:s(?:\s+text:c="(\d+)")?\s*\/>/g, (_, n: string | undefined) => " ".repeat(Number(n ?? 1)))
          .replace(/<text:tab\s*\/>/g, "\t")
          .replace(/<text:line-break\s*\/>/g, "\n")
          .replace(/<[^>]+>/g, ""),
      ),
    )
    .join("\n");
}

function duracao(v: string): number | null {
  const m = /^P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?$/.exec(v);
  if (!m) return null;
  return (Number(m[1] ?? 0) * 86400 + Number(m[2] ?? 0) * 3600 + Number(m[3] ?? 0) * 60 + Number(m[4] ?? 0)) / 86400;
}

function dataIso(v: string): number | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):?(\d{2}(?:\.\d+)?)?)?/.exec(v);
  if (!m) return null;
  const d = serialDeData(Number(m[1]), Number(m[2]), Number(m[3]));
  return d === null ? null : d + (m[4] ? (Number(m[4]) * 3600 + Number(m[5]) * 60 + Number(m[6] ?? 0)) / 86400 : 0);
}

// ------------------------------------------------------------------ leitura

export function lerOds(bytes: Uint8Array, opcoes: OpcoesOds = {}): Planilha {
  const zip = unzipSync(bytes, { filter: (f) => /^(content|styles|settings)\.xml$/.test(f.name) });
  const ler = (n: string): string => (zip[n] ? strFromU8(zip[n]!) : "");
  const conteudo = ler("content.xml");
  if (!conteudo) throw new Error("Arquivo .ods inválido: falta content.xml.");
  const estilosXml = ler("styles.xml");
  const regiao = opcoes.regiao ?? PT_BR;
  const maxCelulas = opcoes.maxCelulas ?? LIMITE_DE_CELULAS;

  const formatos = new Map([...lerFormatos(estilosXml), ...lerFormatos(conteudo)]);
  const estilosBase = new Map([...lerEstilosDeCelula(estilosXml), ...lerEstilosDeCelula(conteudo)]);
  const b = new Construtor(regiao);
  const cacheEstilo = new Map<string, number>();
  const estiloDe = (nome: string | null): { indice: number; formato: string | null } => {
    if (!nome) return { indice: 0, formato: null };
    const cadeia: EstiloOds[] = [];
    for (let n: string | null = nome, i = 0; n && i < 8; i++) {
      const e = estilosBase.get(n);
      if (!e) break;
      cadeia.unshift(e);
      n = e.pai;
    }
    const parcial: Partial<Estilo> = {};
    let dados: string | null = null;
    for (const e of cadeia) {
      Object.assign(parcial, e.parcial);
      dados ??= null;
      if (e.dados) dados = e.dados;
    }
    const formato = dados ? (formatos.get(dados) ?? null) : null;
    const chave = JSON.stringify([parcial, formato]);
    let indice = cacheEstilo.get(chave);
    if (indice === undefined) {
      indice = b.estilo({ ...parcial, ...(formato ? { formato } : {}) });
      cacheEstilo.set(chave, indice);
    }
    return { indice, formato };
  };

  // tamanhos de colunas e linhas (estilos "table-column" e "table-row")
  const tamanhos = new Map<string, { largura?: number | undefined; altura?: number | undefined }>();
  for (const s of els(conteudo, "style")) {
    const nome = attr(s, "name");
    const fam = attr(s, "family");
    if (!nome) continue;
    if (fam === "table-column") tamanhos.set(nome, { largura: comprimento(attr(primeiro(s.miolo, "table-column-properties"), "column-width")) ?? undefined });
    if (fam === "table-row") {
      const p = primeiro(s.miolo, "table-row-properties");
      tamanhos.set(nome, { altura: comprimento(attr(p, "row-height") ?? attr(p, "min-row-height")) ?? undefined });
    }
  }
  const ocultaDaTabela = new Set<string>();
  for (const s of els(conteudo, "style")) if (attr(s, "family") === "table" && attr(primeiro(s.miolo, "table-properties"), "display") === "false") ocultaDaTabela.add(attr(s, "name") ?? "");

  const congelar = lerPaineis(ler("settings.xml"));
  const corpo = conteudo.slice(Math.max(0, conteudo.search(/<office:spreadsheet[\s>]/)));
  let total = 0;
  for (const t of corpo.matchAll(/<table:table(\s[^>]*?)?>([\s\S]*?)<\/table:table>/g)) {
    const ta = { attrs: t[1] ?? "", miolo: "" };
    const nome = attr(ta, "name") ?? "Planilha";
    const aba = b.aba(nome.slice(0, 31));
    if (ocultaDaTabela.has(attr(ta, "style-name") ?? "\0")) aba.oculta = "hidden";
    const fz = congelar.get(nome);
    if (fz) {
      aba.congelarLinhas = fz.linhas;
      aba.congelarColunas = fz.colunas;
    }
    const colunas: Array<{ estilo: string | null }> = [];
    let c0 = 0;
    for (const m of t[2]!.matchAll(/<table:table-column(\s[^>]*?)?\/?>/g)) {
      const e = { attrs: m[1] ?? "", miolo: "" };
      const n = Math.min(Number(attr(e, "number-columns-repeated") ?? 1), 1024);
      const tam = tamanhos.get(attr(e, "style-name") ?? "");
      const visivel = attr(e, "visibility");
      for (let k = 0; k < n; k++) {
        if (tam?.largura && n < 200) aba.largurasColunas.set(c0, tam.largura);
        if (visivel === "collapse" || visivel === "filter") aba.ocultaColunas.add(c0);
        colunas[c0] = { estilo: attr(e, "default-cell-style-name") };
        c0++;
      }
    }

    let l = 0;
    for (const r of t[2]!.matchAll(/<table:table-row(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/table:table-row>)/g)) {
      const re = { attrs: r[1] ?? "", miolo: "" };
      const repetida = Math.min(Number(attr(re, "number-rows-repeated") ?? 1), 100_000);
      const visivel = attr(re, "visibility");
      const alturaLinha = tamanhos.get(attr(re, "style-name") ?? "")?.altura;
      let c = 0;
      type CelulaOds = { c: number; valor: number | string | boolean | null; texto: string; estilo: number; formula?: string; erro?: boolean };
      const celulas: CelulaOds[] = [];
      const mesclas: Array<{ c: number; cs: number; ls: number }> = [];
      for (const m of (r[2] ?? "").matchAll(/<table:(covered-)?table-cell(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/table:(?:covered-)?table-cell>)/g)) {
        const e = { attrs: m[2] ?? "", miolo: m[3] ?? "" };
        const n = Math.min(Number(attr(e, "number-columns-repeated") ?? 1), 16_384);
        const tipo = attr(e, "value-type");
        const nomeEstilo = attr(e, "style-name") ?? colunas[c]?.estilo ?? null;
        const { indice, formato } = estiloDe(nomeEstilo);
        let valor: CelulaOds["valor"] = null;
        let texto = "";
        let est = indice;
        const textoCru = textoDaCelula(e.miolo);
        if (!m[1] && tipo) {
          if (tipo === "float" || tipo === "currency" || tipo === "percentage") valor = Number(attr(e, "value") ?? textoCru);
          else if (tipo === "date") {
            valor = dataIso(attr(e, "date-value") ?? "");
            if (!formato && valor !== null) est = b.estilo({ ...b.planilha.estilos[indice], formato: "dd/mm/yyyy" });
          } else if (tipo === "time") {
            valor = duracao(attr(e, "time-value") ?? "");
            if (!formato && valor !== null) est = b.estilo({ ...b.planilha.estilos[indice], formato: "hh:mm:ss" });
          } else if (tipo === "boolean") valor = attr(e, "boolean-value") === "true";
          else valor = attr(e, "string-value") ?? textoCru;
          if (typeof valor === "number" && Number.isNaN(valor)) valor = textoCru;
          if (valor === null) valor = textoCru;
          texto = typeof valor === "string" ? valor : "";
        }
        const formula = attr(e, "formula");
        const celula: CelulaOds = { c, valor, texto, estilo: est };
        if (formula) {
          const f = formulaDeOds(formula);
          if (f) celula.formula = f;
          if (typeof valor === "string" && /^(#N\/A|#VALUE!|#REF!|#DIV\/0!|#NAME\?|#NUM!|Err:\d+)$/.test(valor)) celula.erro = true;
        }
        const cs = Number(attr(e, "number-columns-spanned") ?? 1);
        const ls = Number(attr(e, "number-rows-spanned") ?? 1);
        if (!m[1] && (cs > 1 || ls > 1)) mesclas.push({ c, cs, ls });
        const vazia = valor === null && !celula.formula;
        // célula vazia só importa se tem estilo visível
        const visivelVazia = vazia && (b.planilha.estilos[est]?.fundo || Object.keys(b.planilha.estilos[est]?.bordas ?? {}).length);
        if (!vazia || visivelVazia) for (let k = 0; k < Math.min(n, vazia ? 64 : n); k++) celulas.push({ ...celula, c: c + k });
        c += n;
      }
      const vazia = celulas.length === 0;
      const reps = vazia ? 1 : Math.min(repetida, 10_000);
      for (let k = 0; k < reps; k++) {
        const ln = l + k;
        for (const ce of celulas) {
          if (++total > maxCelulas) {
            aba.cortada = true;
            return b.planilha;
          }
          b.celula(aba, ln, ce.c, ce.valor, ce.estilo, { ...(ce.erro ? { erro: true } : {}), ...(ce.formula ? { formula: ce.formula } : {}), ...(typeof ce.valor === "string" || ce.erro ? { texto: ce.texto || String(ce.valor ?? "") } : {}) });
        }
        for (const mm of mesclas) aba.mesclagens.push({ l1: ln, c1: mm.c, l2: ln + mm.ls - 1, c2: mm.c + mm.cs - 1 });
        if (alturaLinha) aba.alturasLinhas.set(ln, alturaLinha);
        if (visivel === "collapse" || visivel === "filter") aba.ocultaLinhas.add(ln);
      }
      l += repetida;
    }
    aplicarLarguraPadrao(aba);
  }
  if (!b.planilha.abas.length) throw new Error("Arquivo .ods sem planilhas.");
  return b.planilha;
}

function aplicarLarguraPadrao(aba: Aba): void {
  if (aba.largurasColunas.size) aba.larguraPadrao = 64;
}

function lerPaineis(xml: string): Map<string, { linhas: number; colunas: number }> {
  const mapa = new Map<string, { linhas: number; colunas: number }>();
  for (const m of xml.matchAll(/<config:config-item-map-entry(?:\s[^>]*?)?config:name="([^"]*)"[^>]*>([\s\S]*?)<\/config:config-item-map-entry>/g)) {
    const item = (n: string): number => Number(new RegExp(`config:name="${n}"[^>]*>(-?\\d+)<`).exec(m[2]!)?.[1] ?? 0);
    if (item("HorizontalSplitMode") === 2 || item("VerticalSplitMode") === 2) mapa.set(decodificar(m[1]!), { colunas: item("HorizontalSplitPosition"), linhas: item("VerticalSplitPosition") });
  }
  return mapa;
}
