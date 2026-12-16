import type { Cfvo, Estilo, EstiloCondicional, Intervalo, RegraCondicional } from "./model";
import { attr, decodificar, els, primeiro, type El } from "./xml";

/** Formatação condicional no .xlsx: leitura e gravação (regras na aba, estilos "dxf" no styles.xml). */

type Cor = (e: El | undefined) => string | null;

const bool = (v: string | null, padrao: boolean): boolean => (v === null ? padrao : v === "1" || v === "true");

export function lerDxfs(xmlEstilos: string | null, corDe: Cor): EstiloCondicional[] {
  return els(primeiro(xmlEstilos ?? "", "dxfs")?.miolo ?? "", "dxf").map((d) => {
    const s: EstiloCondicional = {};
    const fonte = primeiro(d.miolo, "font");
    if (fonte) {
      const liga = (tag: string): boolean | undefined => {
        const e = primeiro(fonte.miolo, tag);
        return e ? bool(attr(e, "val"), true) : undefined;
      };
      const b = liga("b");
      const i = liga("i");
      const t = liga("strike");
      const u = primeiro(fonte.miolo, "u");
      if (b !== undefined) s.negrito = b;
      if (i !== undefined) s.italico = i;
      if (t !== undefined) s.tachado = t;
      if (u) s.sublinhado = attr(u, "val") !== "none";
      const cor = corDe(primeiro(fonte.miolo, "color"));
      if (cor) s.cor = cor;
    }
    const preenchimento = primeiro(primeiro(d.miolo, "fill")?.miolo ?? "", "patternFill");
    if (preenchimento && attr(preenchimento, "patternType") !== "none") {
      // no dxf a cor de um preenchimento sólido vem em bgColor
      const cor = corDe(primeiro(preenchimento.miolo, "bgColor")) ?? corDe(primeiro(preenchimento.miolo, "fgColor"));
      if (cor) s.fundo = cor;
    }
    const nf = primeiro(d.miolo, "numFmt");
    if (nf) s.formato = attr(nf, "formatCode") ?? undefined;
    const borda = primeiro(d.miolo, "border");
    if (borda) {
      const bordas: Estilo["bordas"] = {};
      for (const [tag, lado] of [["left", "esq"], ["right", "dir"], ["top", "cima"], ["bottom", "baixo"]] as const) {
        const e = primeiro(borda.miolo, tag);
        const estilo = attr(e, "style");
        if (e && estilo) bordas[lado] = { estilo, cor: corDe(primeiro(e.miolo, "color")) ?? "#000000" };
      }
      if (Object.keys(bordas).length) s.bordas = bordas;
    }
    return s;
  });
}

export function lerCondicionais(xmlAba: string, dxfs: EstiloCondicional[], corDe: Cor, lerIntervalo: (ref: string) => Intervalo): RegraCondicional[] {
  const saida: RegraCondicional[] = [];
  for (const bloco of els(xmlAba, "conditionalFormatting")) {
    const intervalos = (attr(bloco, "sqref") ?? "").split(/\s+/).filter(Boolean).map(lerIntervalo);
    if (!intervalos.length) continue;
    for (const e of els(bloco.miolo, "cfRule")) {
      const tipo = attr(e, "type");
      if (!tipo) continue;
      const r: RegraCondicional = { intervalos, tipo, prioridade: Number(attr(e, "priority") ?? saida.length + 1) };
      const dxf = attr(e, "dxfId");
      if (dxf !== null) r.estilo = { ...(dxfs[Number(dxf)] ?? {}) };
      if (bool(attr(e, "stopIfTrue"), false)) r.pararSeVerdadeiro = true;
      const op = attr(e, "operator");
      if (op) r.operador = op;
      const texto = attr(e, "text");
      if (texto !== null) r.texto = texto;
      const periodo = attr(e, "timePeriod");
      if (periodo) r.periodo = periodo;
      const formulas = els(e.miolo, "formula").map((f) => decodificar(f.miolo));
      if (formulas.length) r.formulas = formulas;
      if (tipo === "top10") {
        r.rank = Number(attr(e, "rank") ?? 10);
        r.percentual = bool(attr(e, "percent"), false);
        r.inferior = bool(attr(e, "bottom"), false);
      }
      if (tipo === "aboveAverage") {
        r.acima = bool(attr(e, "aboveAverage"), true);
        r.igual = bool(attr(e, "equalAverage"), false);
        const dp = attr(e, "stdDev");
        if (dp) r.desvio = Number(dp);
      }
      const escala = primeiro(e.miolo, "colorScale") ?? primeiro(e.miolo, "dataBar") ?? primeiro(e.miolo, "iconSet");
      if (escala) {
        r.cfvo = els(escala.miolo, "cfvo").map((x): Cfvo => {
          const p: Cfvo = { tipo: attr(x, "type") ?? "num" };
          const val = attr(x, "val");
          if (val !== null) p.valor = val;
          if (!bool(attr(x, "gte"), true)) p.gte = false;
          return p;
        });
        const cores = els(escala.miolo, "color").map((c) => corDe(c) ?? "#000000");
        if (cores.length) r.cores = cores;
        if (tipo === "iconSet") {
          r.icones = attr(escala, "iconSet") ?? "3TrafficLights1";
          r.inverter = bool(attr(escala, "reverse"), false);
        }
        if (!bool(attr(escala, "showValue"), true)) r.mostrarValor = false;
      }
      saida.push(r);
    }
  }
  return saida;
}

// ------------------------------------------------------------------ gravação

const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const argb = (c: string): string => `FF${c.replace("#", "").toUpperCase().padStart(6, "0").slice(0, 6)}`;

export function xmlDxf(s: EstiloCondicional): string {
  const liga = (tag: string, v: boolean | undefined): string => (v === undefined ? "" : v ? `<${tag}/>` : `<${tag} val="0"/>`);
  const u = s.sublinhado === undefined ? "" : s.sublinhado ? "<u/>" : '<u val="none"/>';
  const fonte = `${liga("b", s.negrito)}${liga("i", s.italico)}${liga("strike", s.tachado)}${u}${s.cor ? `<color rgb="${argb(s.cor)}"/>` : ""}`;
  const nf = s.formato ? `<numFmt numFmtId="200" formatCode="${X(s.formato)}"/>` : "";
  const fundo = s.fundo ? `<fill><patternFill patternType="solid"><bgColor rgb="${argb(s.fundo)}"/></patternFill></fill>` : "";
  const b = s.bordas;
  const lado = (tag: string, x: { estilo: string; cor: string } | undefined): string => (x ? `<${tag} style="${X(x.estilo)}"><color rgb="${argb(x.cor)}"/></${tag}>` : "");
  const borda = b ? `<border>${lado("left", b.esq)}${lado("right", b.dir)}${lado("top", b.cima)}${lado("bottom", b.baixo)}</border>` : "";
  return `<dxf>${fonte ? `<font>${fonte}</font>` : ""}${nf}${fundo}${borda}</dxf>`;
}

/** XML das regras de uma aba. `dxfId` registra o estilo e devolve o índice dele no styles.xml. */
export function xmlCondicionais(regras: RegraCondicional[], ref: (i: Intervalo) => string, dxfId: (xml: string) => number): string {
  return regras
    .map((r) => {
      const at: string[] = [`type="${X(r.tipo)}"`, `priority="${r.prioridade}"`];
      if (r.estilo) at.push(`dxfId="${dxfId(xmlDxf(r.estilo))}"`);
      if (r.pararSeVerdadeiro) at.push('stopIfTrue="1"');
      if (r.operador) at.push(`operator="${X(r.operador)}"`);
      if (r.texto !== undefined) at.push(`text="${X(r.texto)}"`);
      if (r.periodo) at.push(`timePeriod="${X(r.periodo)}"`);
      if (r.rank !== undefined) at.push(`rank="${r.rank}"`);
      if (r.percentual) at.push('percent="1"');
      if (r.inferior) at.push('bottom="1"');
      if (r.acima === false) at.push('aboveAverage="0"');
      if (r.igual) at.push('equalAverage="1"');
      if (r.desvio) at.push(`stdDev="${r.desvio}"`);
      let miolo = (r.formulas ?? []).map((f) => `<formula>${X(f)}</formula>`).join("");
      const cfvo = (r.cfvo ?? []).map((x) => `<cfvo type="${X(x.tipo)}"${x.valor !== undefined ? ` val="${X(x.valor)}"` : ""}${x.gte === false ? ' gte="0"' : ""}/>`).join("");
      const cores = (r.cores ?? []).map((c) => `<color rgb="${argb(c)}"/>`).join("");
      const valor = r.mostrarValor === false ? ' showValue="0"' : "";
      if (r.tipo === "colorScale") miolo += `<colorScale>${cfvo}${cores}</colorScale>`;
      else if (r.tipo === "dataBar") miolo += `<dataBar${valor}>${cfvo}${cores}</dataBar>`;
      else if (r.tipo === "iconSet") miolo += `<iconSet iconSet="${X(r.icones ?? "3TrafficLights1")}"${r.inverter ? ' reverse="1"' : ""}${valor}>${cfvo}</iconSet>`;
      return `<conditionalFormatting sqref="${r.intervalos.map(ref).join(" ")}"><cfRule ${at.join(" ")}>${miolo}</cfRule></conditionalFormatting>`;
    })
    .join("");
}
