import { attr, decodificar, els, primeiro } from "./xml";
import type { Flutuante, Grafico, Imagem, SerieGrafico, TipoGrafico } from "./model";

/** Leitura dos gráficos de uma aba: planilha → drawing (âncoras) → chart (tipo, séries, título, legenda). */

const EMU_POR_PX = 9525;

/** Resolve o destino de um relacionamento a partir da pasta do arquivo de origem. */
export function resolverCaminho(origem: string, alvo: string): string {
  if (alvo.startsWith("/")) return alvo.slice(1);
  const partes = origem.split("/").slice(0, -1);
  for (const p of alvo.split("/")) {
    if (p === "..") partes.pop();
    else if (p !== "." && p !== "") partes.push(p);
  }
  return partes.join("/");
}

export function caminhoDasRelacoes(arquivo: string): string {
  const i = arquivo.lastIndexOf("/");
  return `${arquivo.slice(0, i)}/_rels/${arquivo.slice(i + 1)}.rels`;
}

export function relacoes(xml: string | null, origem: string): Map<string, { tipo: string; alvo: string }> {
  const m = new Map<string, { tipo: string; alvo: string }>();
  for (const r of els(xml ?? "", "Relationship")) {
    m.set(attr(r, "Id") ?? "", { tipo: attr(r, "Type") ?? "", alvo: resolverCaminho(origem, attr(r, "Target") ?? "") });
  }
  return m;
}

const num = (e: { attrs: string; miolo: string } | undefined, nome: string): number => Number(primeiro(e?.miolo ?? "", nome)?.miolo ?? 0) || 0;

function cache(miolo: string): string[] {
  const pts: string[] = [];
  for (const pt of els(miolo, "pt")) {
    const idx = Number(attr(pt, "idx") ?? pts.length);
    pts[idx] = decodificar(primeiro(pt.miolo, "v")?.miolo ?? "");
  }
  return Array.from(pts, (v) => v ?? "");
}

function refDe(e: { miolo: string } | undefined): { ref: string | null; cache: string[] } {
  if (!e) return { ref: null, cache: [] };
  const f = primeiro(e.miolo, "f");
  return { ref: f ? decodificar(f.miolo) : null, cache: cache(e.miolo) };
}

function corDaSerie(miolo: string): string | undefined {
  const sp = primeiro(miolo, "spPr");
  const cor = sp ? /<(?:\w+:)?solidFill>\s*<(?:\w+:)?srgbClr val="([0-9a-fA-F]{6})"/.exec(sp.miolo) : null;
  return cor ? `#${cor[1]}` : undefined;
}

export function lerGrafico(xml: string): Pick<Grafico, "tipo" | "titulo" | "series" | "legenda" | "empilhado"> | null {
  const area = primeiro(xml, "plotArea");
  if (!area) return null;
  const tipos: Array<[string, TipoGrafico]> = [
    ["barChart", "coluna"], ["lineChart", "linha"], ["areaChart", "area"], ["pieChart", "pizza"], ["doughnutChart", "pizza"], ["scatterChart", "dispersao"],
  ];
  let tipo: TipoGrafico | null = null;
  let miolo = "";
  for (const [tag, t] of tipos) {
    const e = primeiro(area.miolo, tag);
    if (e) {
      tipo = t;
      miolo = e.miolo;
      break;
    }
  }
  if (!tipo) return null;
  if (tipo === "coluna" && attr(primeiro(miolo, "barDir"), "val") === "bar") tipo = "barra";
  const grupo = attr(primeiro(miolo, "grouping"), "val") ?? "";
  const empilhado = /stacked/i.test(grupo);

  const series: SerieGrafico[] = [];
  for (const s of els(miolo, "ser")) {
    const tx = refDe(primeiro(s.miolo, "tx"));
    const valEl = primeiro(s.miolo, tipo === "dispersao" ? "yVal" : "val");
    const catEl = primeiro(s.miolo, tipo === "dispersao" ? "xVal" : "cat");
    const val = refDe(valEl);
    const cat = refDe(catEl);
    const nomeFixo = tx.ref ? undefined : (decodificar(primeiro(primeiro(s.miolo, "tx")?.miolo ?? "", "v")?.miolo ?? "") || undefined);
    const serie: SerieGrafico = {
      nome: tx.ref ? tx.cache[0] : nomeFixo,
      nomeRef: tx.ref ?? undefined,
      valores: val.ref ?? "",
      cor: corDaSerie(s.miolo.replace(/<(?:\w+:)?(?:cat|val|xVal|yVal|tx)[\s>][\s\S]*?<\/(?:\w+:)?(?:cat|val|xVal|yVal|tx)>/g, "")),
      cacheValores: val.cache.map((v) => (v === "" || Number.isNaN(Number(v)) ? null : Number(v))),
    };
    if (tipo === "dispersao") serie.x = cat.ref ?? undefined;
    else serie.categorias = cat.ref ?? undefined;
    serie.cacheCategorias = cat.cache;
    if (serie.valores || serie.cacheValores?.length) series.push(serie);
  }

  const antes = xml.slice(0, xml.search(/<(?:\w+:)?plotArea[\s>]/));
  const titulo = primeiro(antes, "title");
  const textoTitulo = titulo ? els(titulo.miolo, "t").map((t) => decodificar(t.miolo)).join("") : "";
  const pos = attr(primeiro(xml, "legendPos"), "val");
  const temLegenda = primeiro(xml, "legend") !== undefined;
  const legenda = !temLegenda ? null : pos === "b" || pos === "t" || pos === "l" ? pos : "r";
  return { tipo, titulo: textoTitulo || null, series, legenda, empilhado };
}

const MIMES: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp", tif: "image/tiff", tiff: "image/tiff", emf: "image/x-emf", wmf: "image/x-wmf" };

type ComFim = Flutuante & { _fim?: { l: number; c: number; dx: number; dy: number } };

/** Lê gráficos e imagens de uma aba. `ler` devolve o texto de um arquivo do zip e `bytes` o conteúdo cru. */
export function lerDesenhosDaAba(caminhoDaAba: string, ler: (p: string) => string | null, bytes: (p: string) => Uint8Array | null): { graficos: Grafico[]; imagens: Imagem[] } {
  const relsAba = relacoes(ler(caminhoDasRelacoes(caminhoDaAba)), caminhoDaAba);
  const graficos: Grafico[] = [];
  const imagens: Imagem[] = [];
  for (const rel of relsAba.values()) {
    if (!rel.tipo.endsWith("/drawing")) continue;
    const desenho = ler(rel.alvo);
    if (!desenho) continue;
    const relsDes = relacoes(ler(caminhoDasRelacoes(rel.alvo)), rel.alvo);
    const ancoras = /<(?:\w+:)?(oneCellAnchor|twoCellAnchor|absoluteAnchor)[\s>][\s\S]*?<\/(?:\w+:)?\1>/g;
    for (const m of desenho.matchAll(ancoras)) {
      const a = m[0];
      const tipoAncora = m[1]!;
      const ext = primeiro(a, "ext");
      const de = primeiro(a, "from");
      const ate = primeiro(a, "to");
      const pos = primeiro(a, "pos");
      const posicao =
        tipoAncora === "absoluteAnchor"
          ? { l: 0, c: 0, dx: Number(attr(pos, "x") ?? 0) / EMU_POR_PX, dy: Number(attr(pos, "y") ?? 0) / EMU_POR_PX }
          : { c: num(de, "col"), dx: num(de, "colOff") / EMU_POR_PX, l: num(de, "row"), dy: num(de, "rowOff") / EMU_POR_PX };
      // o tamanho de uma âncora de duas células só se sabe com as larguras da aba (resolvido depois)
      const tamanho = { largura: Number(attr(ext, "cx") ?? 0) / EMU_POR_PX, altura: Number(attr(ext, "cy") ?? 0) / EMU_POR_PX };
      const fim = tipoAncora === "twoCellAnchor" && ate ? { c: num(ate, "col"), dx: num(ate, "colOff") / EMU_POR_PX, l: num(ate, "row"), dy: num(ate, "rowOff") / EMU_POR_PX } : null;
      const completar = <T extends Flutuante>(o: T): T => {
        if (fim) (o as ComFim)._fim = fim;
        return o;
      };

      const ch = /<(?:\w+:)?chart\s[^>]*?r:id="([^"]+)"/.exec(a);
      if (ch) {
        const alvo = relsDes.get(ch[1]!);
        const xmlChart = alvo ? ler(alvo.alvo) : null;
        const dados = xmlChart ? lerGrafico(xmlChart) : null;
        if (!xmlChart || !dados) continue;
        const g: Grafico = { ...dados, ...posicao, ...tamanho, xmlOriginal: xmlChart };
        if (fim || (g.largura > 0 && g.altura > 0)) graficos.push(completar(g));
        continue;
      }
      const blip = /<(?:\w+:)?blip\s[^>]*?r:embed="([^"]+)"/.exec(a);
      if (!blip) continue;
      const alvo = relsDes.get(blip[1]!);
      const dados = alvo ? bytes(alvo.alvo) : null;
      if (!alvo || !dados) continue;
      const extensao = alvo.alvo.slice(alvo.alvo.lastIndexOf(".") + 1).toLowerCase();
      const img: Imagem = { tipo: "imagem", mime: MIMES[extensao] ?? "application/octet-stream", dados, nome: attr(primeiro(a, "cNvPr"), "name") ?? undefined, ...posicao, ...tamanho };
      if (fim || (img.largura > 0 && img.altura > 0)) imagens.push(completar(img));
    }
  }
  return { graficos, imagens };
}
