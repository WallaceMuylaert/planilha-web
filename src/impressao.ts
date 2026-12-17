/** Impressão: monta uma página HTML com a aba (ou a área de impressão) para o navegador imprimir ou salvar em PDF. */
import type { Aba, Borda, ConfigImpressao, Estilo, Intervalo } from "./model";
export type { ConfigImpressao } from "./model";
import { chave } from "./model";
import type { Efeito } from "./condicional";
import { pilhaDeFonte } from "./fontes";

const esc = (s: string): string =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

const cssBorda = (b: Borda | undefined): string | null => {
  if (!b) return null;
  const larg = b.estilo === "thick" ? 3 : b.estilo === "medium" || b.estilo.startsWith("medium") ? 2 : 1;
  const tipo = b.estilo === "double" ? "double" : b.estilo.includes("dash") ? "dashed" : b.estilo === "dotted" || b.estilo === "hair" ? "dotted" : "solid";
  return `${b.estilo === "double" ? 3 : larg}px ${tipo} ${b.cor || "#000"}`;
};

/** Parte usada da aba (ou a área de impressão), já sem passar do que existe. */
export function intervaloDeImpressao(aba: Aba, cfg: ConfigImpressao = {}): Intervalo | null {
  if (cfg.area) return cfg.area;
  let l2 = -1, c2 = -1;
  for (const [k, cel] of aba.celulas) {
    if (cel.valor === null && !cel.texto) continue;
    const i = k.indexOf(",");
    const l = +k.slice(0, i), c = +k.slice(i + 1);
    if (l > l2) l2 = l;
    if (c > c2) c2 = c;
  }
  for (const m of aba.mesclagens) {
    if (m.l2 > l2 && l2 >= m.l1) l2 = m.l2;
    if (m.c2 > c2 && c2 >= m.c1) c2 = m.c2;
  }
  return l2 < 0 ? null : { l1: 0, c1: 0, l2, c2 };
}

/** Página HTML completa para imprimir. `efeito` traz o que tabelas e formatação condicional mudam. */
export function htmlDeImpressao(
  aba: Aba, estilos: Estilo[], cfg: ConfigImpressao = {}, efeito?: (l: number, c: number) => Efeito | null,
): string {
  const r = intervaloDeImpressao(aba, cfg);
  const m = cfg.margens ?? { esq: 0.7, dir: 0.7, cima: 0.75, baixo: 0.75 };
  const pagina = `@page{size:A4 ${cfg.paisagem ? "landscape" : "portrait"};margin:${m.cima}in ${m.dir}in ${m.baixo}in ${m.esq}in}`;
  const cabeca = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(aba.nome)}</title><style>${pagina}
body{margin:0;-webkit-print-color-adjust:exact;print-color-adjust:exact}
table{border-collapse:collapse;table-layout:fixed}
td{overflow:hidden;padding:0 3px;box-sizing:border-box;font-size:11pt;vertical-align:bottom;white-space:nowrap}
${aba.mostrarGrade ? "td{outline:0.5px solid #d4d4d4;outline-offset:-0.5px}" : ""}
thead{display:table-header-group}
</style></head><body>`;
  if (!r) return `${cabeca}</body></html>`;

  const colunas: number[] = [];
  for (let c = r.c1; c <= r.c2; c++) if (!aba.ocultaColunas.has(c)) colunas.push(c);
  const largura = (c: number): number => aba.largurasColunas.get(c) ?? aba.larguraPadrao;
  const total = colunas.reduce((s, c) => s + largura(c), 0);
  // A4 útil em px (96 dpi): 8,27 x 11,69 pol. menos as margens
  const util = ((cfg.paisagem ? 11.69 : 8.27) - m.esq - m.dir) * 96;
  const escala = cfg.ajustarLargura && total > util ? util / total : 1;

  // mesclagens: a âncora recebe colspan/rowspan; as outras células somem
  const cobertas = new Set<string>();
  const ancoras = new Map<string, { cs: number; rs: number }>();
  for (const mg of aba.mesclagens) {
    let cs = 0, rs = 0;
    for (let c = mg.c1; c <= mg.c2; c++) if (!aba.ocultaColunas.has(c)) cs++;
    for (let l = mg.l1; l <= mg.l2; l++) if (!aba.ocultaLinhas.has(l)) rs++;
    ancoras.set(chave(mg.l1, mg.c1), { cs, rs });
    for (let l = mg.l1; l <= mg.l2; l++) for (let c = mg.c1; c <= mg.c2; c++) if (l !== mg.l1 || c !== mg.c1) cobertas.add(chave(l, c));
  }

  const linha = (l: number): string => {
    const alt = aba.alturasLinhas.get(l) ?? aba.alturaPadrao;
    let h = `<tr style="height:${alt}px">`;
    for (const c of colunas) {
      const k = chave(l, c);
      if (cobertas.has(k)) continue;
      const cel = aba.celulas.get(k);
      const est = cel ? estilos[cel.estilo] : undefined;
      const ef = efeito?.(l, c) ?? null;
      const css: string[] = [];
      if (est) {
        css.push(`font-family:${pilhaDeFonte(est.fonte)}`.replace(/"/g, "'"), `font-size:${est.tamanho}pt`);
        if (!est.corAutomatica) css.push(`color:${est.cor}`);
        if (est.quebra) css.push("white-space:normal;word-wrap:break-word");
        css.push(`vertical-align:${est.alinhamentoV === "center" ? "middle" : est.alinhamentoV}`);
      }
      const negrito = ef?.negrito ?? est?.negrito;
      const italico = ef?.italico ?? est?.italico;
      const sub = ef?.sublinhado ?? est?.sublinhado;
      const tach = ef?.tachado ?? est?.tachado;
      if (negrito) css.push("font-weight:bold");
      if (italico) css.push("font-style:italic");
      if (sub || tach) css.push(`text-decoration:${[sub ? "underline" : "", tach ? "line-through" : ""].join(" ").trim()}`);
      if (ef?.cor) css.push(`color:${ef.cor}`);
      const fundo = ef?.fundo ?? est?.fundo;
      if (fundo) css.push(`background:${fundo}`);
      let al = est?.alinhamentoH ?? "general";
      if (al === "general") al = typeof cel?.valor === "number" ? "right" : typeof cel?.valor === "boolean" || cel?.erro ? "center" : "left";
      if (al !== "left") css.push(`text-align:${al === "fill" ? "left" : al}`);
      const lados = { esq: "left", dir: "right", cima: "top", baixo: "bottom" } as const;
      for (const lado of ["esq", "dir", "cima", "baixo"] as const) {
        const b = cssBorda(ef?.bordas?.[lado] ?? est?.bordas[lado]);
        if (b) css.push(`border-${lados[lado]}:${b}`);
      }
      const a = ancoras.get(k);
      const span = a ? `${a.cs > 1 ? ` colspan="${a.cs}"` : ""}${a.rs > 1 ? ` rowspan="${a.rs}"` : ""}` : "";
      const texto = ef?.esconderValor ? "" : (cel?.texto ?? "");
      h += `<td${span}${css.length ? ` style="${esc(css.join(";"))}"` : ""}>${esc(texto)}</td>`;
    }
    return `${h}</tr>`;
  };

  const rep = cfg.repetirLinhas;
  let thead = "";
  let corpo = "";
  for (let l = r.l1; l <= r.l2; l++) {
    if (aba.ocultaLinhas.has(l)) continue;
    if (rep && l >= rep.l1 && l <= rep.l2) thead += linha(l);
    else corpo += linha(l);
  }
  // linhas repetidas fora da área também entram no cabeçalho
  if (rep && (rep.l2 < r.l1 || rep.l1 > r.l2)) {
    thead = "";
    for (let l = rep.l1; l <= rep.l2; l++) if (!aba.ocultaLinhas.has(l)) thead += linha(l);
  }
  const cols = colunas.map((c) => `<col style="width:${largura(c)}px">`).join("");
  const zoom = escala < 1 ? ` style="zoom:${escala.toFixed(4)}"` : "";
  return `${cabeca}<table${zoom}><colgroup>${cols}</colgroup>${thead ? `<thead>${thead}</thead>` : ""}<tbody>${corpo}</tbody></table></body></html>`;
}
