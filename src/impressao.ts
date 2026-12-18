/** Impressão: monta uma página HTML com a aba (ou a área de impressão) para o navegador imprimir ou salvar em PDF. */
import { PAPEIS, PAPEL_PADRAO } from "./papel";
import { cssDeCabecalhoRodape } from "./cabecalho";
import type { Aba, Borda, ConfigImpressao, Estilo, Intervalo } from "./model";
export type { ConfigImpressao } from "./model";
import { chave } from "./model";
import type { Efeito } from "./condicional";
import { pilhaDeFonte } from "./fontes";
import { ancoraDePosicao, posicaoAbsoluta } from "./grafico";

/** Gráfico ou imagem já convertido em imagem, ancorado como na planilha (célula + deslocamento em px). */
export interface ObjetoImpresso {
  l: number;
  c: number;
  dx: number;
  dy: number;
  largura: number;
  altura: number;
  src: string;
}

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
  // gráficos e imagens também contam como "usado" (como no Excel)
  for (const o of [...(aba.graficos ?? []), ...(aba.imagens ?? [])]) {
    const pos = posicaoAbsoluta(aba, o);
    const fim = ancoraDePosicao(aba, pos.x + o.largura, pos.y + o.altura);
    if (fim.l > l2) l2 = fim.l;
    if (fim.c > c2) c2 = fim.c;
  }
  return l2 < 0 ? null : { l1: 0, c1: 0, l2, c2 };
}

/** Página HTML completa para imprimir. `efeito` traz o que tabelas e formatação condicional mudam. */
export function htmlDeImpressao(
  aba: Aba, estilos: Estilo[], cfg: ConfigImpressao = {}, efeito?: (l: number, c: number) => Efeito | null,
  objetos: ObjetoImpresso[] = [],
  contexto: { arquivo?: string | undefined; agora?: Date } = {},
): string {
  const r = intervaloDeImpressao(aba, cfg);
  const m = cfg.margens ?? { esq: 0.7, dir: 0.7, cima: 0.75, baixo: 0.75 };
  const ctxCab = { arquivo: contexto.arquivo, aba: aba.nome, agora: contexto.agora ?? new Date() };
  // cabeçalho e rodapé nas margens da página (caixas de margem do CSS: Chrome e Edge; Firefox ainda ignora)
  const faixas = cssDeCabecalhoRodape(cfg, ctxCab);
  const pagina = `@page{size:${PAPEIS[cfg.papel ?? PAPEL_PADRAO].css} ${cfg.paisagem ? "landscape" : "portrait"};margin:${m.cima}in ${m.dir}in ${m.baixo}in ${m.esq}in;${faixas.dentro}}${faixas.fora}`;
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
  // largura útil em px (96 dpi): a do papel menos as margens
  const folha = PAPEIS[cfg.papel ?? PAPEL_PADRAO];
  const util = ((cfg.paisagem ? folha.alt : folha.larg) - m.esq - m.dir) * 96;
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
        if (est.recuo) css.push(`padding-${est.alinhamentoH === "right" ? "right" : "left"}:${est.recuo * 9 + 3}px`);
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
      // no papel só ficam o texto de lado (±90°) e o empilhado; os ângulos intermediários saem na horizontal.
      // A rotação vai num <span>, para não girar também o fundo e as bordas da célula.
      const r = est?.rotacao;
      const interno = r === 90 ? `<span style="display:inline-block;writing-mode:vertical-rl;transform:rotate(180deg)">${esc(texto)}</span>`
        : r === -90 ? `<span style="display:inline-block;writing-mode:vertical-rl">${esc(texto)}</span>`
        : r === 255 ? `<span style="display:inline-block;writing-mode:vertical-rl;text-orientation:upright">${esc(texto)}</span>`
        : esc(texto);
      h += `<td${span}${css.length ? ` style="${esc(css.join(";"))}"` : ""}>${interno}</td>`;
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

  // gráficos e imagens: posição na área = posição na planilha menos a do canto da área
  let flutuantes = "";
  const altTotal = (de: number, ate: number): number => {
    let h = 0;
    for (let l = de; l <= ate; l++) if (!aba.ocultaLinhas.has(l)) h += aba.alturasLinhas.get(l) ?? aba.alturaPadrao;
    return h;
  };
  const altCab = rep && (rep.l2 < r.l1 || rep.l1 > r.l2) ? altTotal(rep.l1, rep.l2) : 0;
  const altArea = altTotal(r.l1, r.l2);
  if (objetos.length) {
    const canto = posicaoAbsoluta(aba, { l: r.l1, c: r.c1, dx: 0, dy: 0 });
    for (const o of objetos) {
      const pos = posicaoAbsoluta(aba, o);
      const x = pos.x - canto.x;
      const y = pos.y - canto.y + altCab;
      if (x + o.largura <= 0 || y + o.altura <= 0 || x >= total || y >= altArea + altCab) continue;
      flutuantes += `<img alt="" src="${esc(o.src)}" style="position:absolute;left:${Math.round(x)}px;top:${Math.round(y)}px;width:${Math.round(o.largura)}px;height:${Math.round(o.altura)}px">`;
    }
  }
  const tabela = `<table><colgroup>${cols}</colgroup>${thead ? `<thead>${thead}</thead>` : ""}<tbody>${corpo}</tbody></table>`;
  const envolta = flutuantes ? `<div style="position:relative;width:${total}px;overflow:hidden">${tabela}${flutuantes}</div>` : tabela;
  return `${cabeca}<div${zoom}>${envolta}</div></body></html>`;
}
