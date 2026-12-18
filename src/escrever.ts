import { strToU8, zipSync } from "fflate";
import { PAPEIS, PAPEL_PADRAO } from "./papel";
import { grupoDoResumo, nivelMaximo, recolhido, type Eixo } from "./grupos";

/** O Excel marca com `collapsed` o resumo de um grupo recolhido. */
function recolhidaAbaixo(aba: Aba, eixo: Eixo, k: number): boolean {
  const g = grupoDoResumo(aba, eixo, k);
  return !!g && recolhido(aba, eixo, g);
}
import { indiceParaColuna } from "./xlsx";
import type { Aba, Borda, Estilo, Planilha } from "./model";
import { FORMATOS_EMBUTIDOS } from "./numfmt";
import { xmlCondicionais } from "./condicionalXlsx";
import { xmlValidacoes } from "./validacao";
import { xmlTabela } from "./tabela";
import { xmlComentarios, xmlLinks, xmlVmlDasNotas } from "./notas";
import { xmlDoDesenho, xmlDoGrafico } from "./escreverGraficos";

/** Grava a planilha em .xlsx. Guarda o que o leitor entende: valores, fórmulas, estilos, mesclagens, tamanhos, painéis congelados. */

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const NS_R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

export function escaparXml(s: string): string {
  return s
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
    // caracteres de controle não existem em XML 1.0
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "");
}

const argb = (cor: string): string => `FF${cor.replace("#", "").toUpperCase().padStart(6, "0").slice(0, 6)}`;

class Pool {
  readonly itens: string[] = [];
  readonly #idx = new Map<string, number>();
  id(xml: string): number {
    const i = this.#idx.get(xml);
    if (i !== undefined) return i;
    this.#idx.set(xml, this.itens.length);
    this.itens.push(xml);
    return this.itens.length - 1;
  }
}

const IDS_EMBUTIDOS = new Map<string, number>();
for (const [id, f] of Object.entries(FORMATOS_EMBUTIDOS)) if (!IDS_EMBUTIDOS.has(f)) IDS_EMBUTIDOS.set(f, Number(id));

function xmlFonte(e: Estilo): string {
  return `<font>${e.negrito ? "<b/>" : ""}${e.italico ? "<i/>" : ""}${e.tachado ? "<strike/>" : ""}${e.sublinhado ? "<u/>" : ""}<sz val="${e.tamanho}"/>${e.corAutomatica ? '<color theme="1"/>' : `<color rgb="${argb(e.cor)}"/>`}<name val="${escaparXml(e.fonte)}"/></font>`;
}

function xmlBorda(b: Estilo["bordas"]): string {
  const lado = (nome: string, x: Borda | undefined): string => (x ? `<${nome} style="${escaparXml(x.estilo)}"><color rgb="${argb(x.cor)}"/></${nome}>` : `<${nome}/>`);
  return `<border>${lado("left", b.esq)}${lado("right", b.dir)}${lado("top", b.cima)}${lado("bottom", b.baixo)}<diagonal/></border>`;
}

function xmlEstilos(estilos: Estilo[], dxfs: string[] = []): string {
  const fontes = new Pool();
  const fundos = new Pool();
  const bordas = new Pool();
  fundos.id('<fill><patternFill patternType="none"/></fill>');
  fundos.id('<fill><patternFill patternType="gray125"/></fill>');
  const formatos = new Map<string, number>();
  const xfs = (estilos.length ? estilos : [] as Estilo[]).map((e) => {
    const f = fontes.id(xmlFonte(e));
    const fu = e.fundo ? fundos.id(`<fill><patternFill patternType="solid"><fgColor rgb="${argb(e.fundo)}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
    const b = bordas.id(xmlBorda(e.bordas));
    let nf = IDS_EMBUTIDOS.get(e.formato) ?? (e.formato === "General" ? 0 : -1);
    if (nf < 0) {
      if (!formatos.has(e.formato)) formatos.set(e.formato, 164 + formatos.size);
      nf = formatos.get(e.formato)!;
    }
    const alinha = e.alinhamentoH !== "general" || e.alinhamentoV !== "bottom" || e.quebra || !!e.recuo || !!e.rotacao;
    const rot = e.rotacao === 255 ? 255 : e.rotacao ? (e.rotacao > 0 ? e.rotacao : 90 - e.rotacao) : 0; // abaixo da horizontal: 90 + graus
    const al = alinha ? `<alignment${e.alinhamentoH !== "general" ? ` horizontal="${e.alinhamentoH}"` : ""}${e.alinhamentoV !== "bottom" ? ` vertical="${e.alinhamentoV}"` : ""}${rot ? ` textRotation="${rot}"` : ""}${e.quebra ? ' wrapText="1"' : ""}${e.recuo ? ` indent="${e.recuo}"` : ""}/>` : "";
    const attrs = `numFmtId="${nf}" fontId="${f}" fillId="${fu}" borderId="${b}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"${alinha ? ' applyAlignment="1"' : ""}`;
    return al ? `<xf ${attrs}>${al}</xf>` : `<xf ${attrs}/>`;
  });
  const nfXml = [...formatos].map(([cod, id]) => `<numFmt numFmtId="${id}" formatCode="${escaparXml(cod)}"/>`).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet ${NS}>${formatos.size ? `<numFmts count="${formatos.size}">${nfXml}</numFmts>` : ""}<fonts count="${fontes.itens.length}">${fontes.itens.join("")}</fonts><fills count="${fundos.itens.length}">${fundos.itens.join("")}</fills><borders count="${bordas.itens.length}">${bordas.itens.join("")}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>${dxfs.length ? `<dxfs count="${dxfs.length}">${dxfs.join("")}</dxfs>` : ""}</styleSheet>`;
}

const EXTENSOES: Record<string, string> = { "image/png": "png", "image/jpeg": "jpeg", "image/gif": "gif", "image/bmp": "bmp", "image/svg+xml": "svg", "image/webp": "webp", "image/tiff": "tiff", "image/x-emf": "emf", "image/x-wmf": "wmf" };

const larguraEmCaracteres = (px: number): number => Math.round((px / 7) * 1e6) / 1e6;

function xmlAba(aba: Aba, compartilhadas: Map<string, number>, lista: string[], temDesenho = false, condicionais = "", tabelas: string[] = [], links = "", vml: string | null = null): string {
  const sst = (t: string): number => {
    let i = compartilhadas.get(t);
    if (i === undefined) {
      i = lista.length;
      lista.push(t);
      compartilhadas.set(t, i);
    }
    return i;
  };
  const porLinha = new Map<number, Array<[number, import("./model").Celula]>>();
  for (const [k, cel] of aba.celulas) {
    const [l, c] = k.split(",").map(Number) as [number, number];
    if (!porLinha.has(l)) porLinha.set(l, []);
    porLinha.get(l)!.push([c, cel]);
  }
  for (const l of aba.alturasLinhas.keys()) if (!porLinha.has(l)) porLinha.set(l, []);
  for (const l of aba.ocultaLinhas) if (!porLinha.has(l)) porLinha.set(l, []);
  // o resumo (a linha depois do grupo) também precisa existir: é nela que o Excel guarda `collapsed`
  for (const l of aba.nivelLinhas?.keys() ?? []) for (const k of [l, l + 1]) if (!porLinha.has(k)) porLinha.set(k, []);

  const linhas = [...porLinha.keys()].sort((a, b) => a - b).map((l) => {
    const ht = aba.alturasLinhas.get(l);
    const cels = porLinha.get(l)!.sort((a, b) => a[0] - b[0]).map(([c, cel]) => {
      const ref = `${indiceParaColuna(c)}${l + 1}`;
      const s = cel.estilo ? ` s="${cel.estilo}"` : "";
      const f = cel.formula !== undefined
        ? cel.derrame
          ? `<f t="array" ref="${ref}:${indiceParaColuna(c + cel.derrame.cols - 1)}${l + cel.derrame.filas}">${escaparXml(cel.formula)}</f>`
          : `<f>${escaparXml(cel.formula)}</f>`
        : "";
      const v = cel.valor;
      if (cel.erro) return `<c r="${ref}"${s} t="e">${f}<v>${escaparXml(String(v ?? "#VALUE!"))}</v></c>`;
      if (typeof v === "number") return `<c r="${ref}"${s}>${f}<v>${Number.isFinite(v) ? String(v) : "0"}</v></c>`;
      if (typeof v === "boolean") return `<c r="${ref}"${s} t="b">${f}<v>${v ? 1 : 0}</v></c>`;
      if (typeof v === "string" && v !== "") return f ? `<c r="${ref}"${s} t="str">${f}<v>${escaparXml(v)}</v></c>` : `<c r="${ref}"${s} t="s"><v>${sst(v)}</v></c>`;
      return f ? `<c r="${ref}"${s}>${f}</c>` : `<c r="${ref}"${s}/>`;
    });
    const attrs = `r="${l + 1}"${ht !== undefined ? ` ht="${ht * 0.75}" customHeight="1"` : ""}${aba.ocultaLinhas.has(l) ? ' hidden="1"' : ""}${aba.nivelLinhas?.get(l) ? ` outlineLevel="${aba.nivelLinhas.get(l)}"` : ""}${recolhidaAbaixo(aba, "linhas", l) ? ' collapsed="1"' : ""}`;
    return `<row ${attrs}>${cels.join("")}</row>`;
  });

  const colunas = new Set<number>([...aba.largurasColunas.keys(), ...aba.ocultaColunas, ...[...(aba.nivelColunas?.keys() ?? [])].flatMap((k) => [k, k + 1])]);
  const cols = [...colunas].sort((a, b) => a - b).map((c) => {
    const w = aba.largurasColunas.get(c);
    return `<col min="${c + 1}" max="${c + 1}" width="${larguraEmCaracteres(w ?? aba.larguraPadrao)}" customWidth="1"${aba.ocultaColunas.has(c) ? ' hidden="1"' : ""}${aba.nivelColunas?.get(c) ? ` outlineLevel="${aba.nivelColunas.get(c)}"` : ""}${recolhidaAbaixo(aba, "colunas", c) ? ' collapsed="1"' : ""}/>`;
  });

  const congelado = aba.congelarLinhas > 0 || aba.congelarColunas > 0;
  const topo = `${indiceParaColuna(aba.congelarColunas)}${aba.congelarLinhas + 1}`;
  const painel = congelado
    ? `<pane${aba.congelarColunas ? ` xSplit="${aba.congelarColunas}"` : ""}${aba.congelarLinhas ? ` ySplit="${aba.congelarLinhas}"` : ""} topLeftCell="${topo}" activePane="${aba.congelarLinhas && aba.congelarColunas ? "bottomRight" : aba.congelarLinhas ? "bottomLeft" : "topRight"}" state="frozen"/>`
    : "";
  const mesclas = aba.mesclagens.map((m) => `<mergeCell ref="${indiceParaColuna(m.c1)}${m.l1 + 1}:${indiceParaColuna(m.c2)}${m.l2 + 1}"/>`);

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS} ${NS_R}>${aba.impressao?.ajustarLargura ? '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' : ""}<sheetViews><sheetView workbookViewId="0"${aba.mostrarGrade ? "" : ' showGridLines="0"'}>${painel}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="${aba.alturaPadrao * 0.75}" defaultColWidth="${larguraEmCaracteres(aba.larguraPadrao)}"${nivelMaximo(aba, "linhas") ? ` outlineLevelRow="${nivelMaximo(aba, "linhas")}"` : ""}${nivelMaximo(aba, "colunas") ? ` outlineLevelCol="${nivelMaximo(aba, "colunas")}"` : ""}/>${cols.length ? `<cols>${cols.join("")}</cols>` : ""}<sheetData>${linhas.join("")}</sheetData>${xmlFiltro(aba)}${mesclas.length ? `<mergeCells count="${mesclas.length}">${mesclas.join("")}</mergeCells>` : ""}${condicionais}${xmlValidacoes(aba.validacoes ?? [], (m) => `${indiceParaColuna(m.c1)}${m.l1 + 1}:${indiceParaColuna(m.c2)}${m.l2 + 1}`)}${links}${xmlPagina(aba)}${temDesenho ? '<drawing r:id="rId1"/>' : ""}${vml ? `<legacyDrawing r:id="${vml}"/>` : ""}${tabelas.length ? `<tableParts count="${tabelas.length}">${tabelas.map((id) => `<tablePart r:id="${id}"/>`).join("")}</tableParts>` : ""}</worksheet>`;
}

function xmlFiltro(aba: Aba): string {
  const f = aba.filtro;
  // filtro de tabela: vai dentro do arquivo da tabela, não da aba
  if (!f || (f.tabela && aba.tabelas?.some((t) => t.nome === f.tabela))) return "";
  const i = f.intervalo;
  const colunas = [...f.colunas].sort((a, b) => a[0] - b[0]).map(([c, marcados]) => {
    const itens = [...marcados].filter((t) => t !== "").map((t) => `<filter val="${escaparXml(t)}"/>`).join("");
    return `<filterColumn colId="${c - i.c1}"><filters${marcados.has("") ? ' blank="1"' : ""}>${itens}</filters></filterColumn>`;
  });
  return `<autoFilter ref="${indiceParaColuna(i.c1)}${i.l1 + 1}:${indiceParaColuna(i.c2)}${i.l2 + 1}">${colunas.join("")}</autoFilter>`;
}

/** Gera os bytes de um .xlsx. */
export function escreverXlsx(p: Planilha): Uint8Array {
  const compartilhadas = new Map<string, number>();
  const lista: string[] = [];
  const abas = p.abas.length ? p.abas : [];
  const arquivos: Record<string, Uint8Array> = {};
  const extras: string[] = [];
  let nGraficos = 0;
  let nDesenhos = 0;
  let nTabelas = 0;
  let nNotas = 0;
  const dxfs = new Pool();
  const midias = new Set<string>();
  let nImagens = 0;
  const rel = (id: number, tipo: string, alvo: string): string => `<Relationship Id="rId${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${tipo}" Target="${alvo}"/>`;
  const relacoes = (xs: string[]): Uint8Array => strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${xs.join("")}</Relationships>`);
  abas.forEach((a, i) => {
    const objetos = [...(a.imagens ?? []), ...(a.graficos ?? [])];
    const regras = xmlCondicionais(a.condicionais ?? [], (m) => `${indiceParaColuna(m.c1)}${m.l1 + 1}:${indiceParaColuna(m.c2)}${m.l2 + 1}`, (x) => dxfs.id(x));
    const relsAba: string[] = [];
    const idsTabelas: string[] = [];
    let proximo = objetos.length ? 2 : 1;
    const ref = (m: { l1: number; c1: number; l2: number; c2: number }): string => `${indiceParaColuna(m.c1)}${m.l1 + 1}:${indiceParaColuna(m.c2)}${m.l2 + 1}`;
    for (const t of a.tabelas ?? []) {
      const n = ++nTabelas;
      arquivos[`xl/tables/table${n}.xml`] = strToU8(xmlTabela(a, t, n, ref));
      extras.push(`<Override PartName="/xl/tables/table${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`);
      const id = proximo++;
      relsAba.push(rel(id, "table", `../tables/table${n}.xml`));
      idsTabelas.push(`rId${id}`);
    }
    const links = xmlLinks(a.links ?? new Map(), proximo);
    proximo += links.rels.length;
    relsAba.push(...links.rels);
    let idVml: string | null = null;
    if (a.comentarios?.size) {
      const n = ++nNotas;
      arquivos[`xl/comments${n}.xml`] = strToU8(xmlComentarios(a.comentarios));
      arquivos[`xl/drawings/vmlDrawing${n}.vml`] = strToU8(xmlVmlDasNotas(a.comentarios, n));
      extras.push(`<Override PartName="/xl/comments${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`);
      midias.add('<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>');
      relsAba.push(rel(proximo++, "comments", `../comments${n}.xml`));
      idVml = `rId${proximo}`;
      relsAba.push(rel(proximo++, "vmlDrawing", `../drawings/vmlDrawing${n}.vml`));
    }
    arquivos[`xl/worksheets/sheet${i + 1}.xml`] = strToU8(xmlAba(a, compartilhadas, lista, objetos.length > 0, regras, idsTabelas, links.xml, idVml));
    if (!objetos.length) {
      if (relsAba.length) arquivos[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = relacoes(relsAba);
      return;
    }
    const d = ++nDesenhos;
    arquivos[`xl/drawings/drawing${d}.xml`] = strToU8(xmlDoDesenho(a, objetos));
    extras.push(`<Override PartName="/xl/drawings/drawing${d}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
    arquivos[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = relacoes([rel(1, "drawing", `../drawings/drawing${d}.xml`), ...relsAba]);
    const rels = objetos.map((g, k) => {
      if (g.tipo === "imagem") {
        const extensao = EXTENSOES[g.mime] ?? "bin";
        midias.add(`<Default Extension="${extensao}" ContentType="${extensao === "bin" ? "application/octet-stream" : g.mime}"/>`);
        const nome = `image${++nImagens}.${extensao}`;
        arquivos[`xl/media/${nome}`] = g.dados;
        return rel(k + 1, "image", `../media/${nome}`);
      }
      const n = ++nGraficos;
      arquivos[`xl/charts/chart${n}.xml`] = strToU8(xmlDoGrafico(g));
      extras.push(`<Override PartName="/xl/charts/chart${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
      return rel(k + 1, "chart", `../charts/chart${n}.xml`);
    });
    arquivos[`xl/drawings/_rels/drawing${d}.xml.rels`] = relacoes(rels);
  });
  const sst = lista.map((t) => `<si><t xml:space="preserve">${escaparXml(t)}</t></si>`).join("");
  arquivos["xl/sharedStrings.xml"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst ${NS} count="${lista.length}" uniqueCount="${lista.length}">${sst}</sst>`);
  arquivos["xl/styles.xml"] = strToU8(xmlEstilos(p.estilos, dxfs.itens));
  arquivos["xl/workbook.xml"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook ${NS} ${NS_R}><bookViews><workbookView/></bookViews><sheets>${abas.map((a, i) => `<sheet name="${escaparXml(a.nome.slice(0, 31))}" sheetId="${i + 1}"${a.oculta ? ` state="${a.oculta}"` : ""} r:id="rId${i + 1}"/>`).join("")}</sheets>${xmlNomesDefinidos(p, abas)}</workbook>`);
  arquivos["xl/_rels/workbook.xml.rels"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${abas.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${abas.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId${abas.length + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`);
  arquivos["_rels/.rels"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  arquivos["[Content_Types].xml"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...midias].join("")}<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${abas.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>${extras.join("")}</Types>`);
  return zipSync(arquivos);
}

/** `pageMargins` e `pageSetup` (só se a aba tiver configuração de página). */
function xmlPagina(aba: Aba): string {
  const cfg = aba.impressao;
  if (!cfg || (!cfg.paisagem && !cfg.ajustarLargura && !cfg.margens && !cfg.papel && !cfg.cabecalho && !cfg.rodape && !cfg.primeiraDiferente && !cfg.paresDiferentes)) return "";
  const m = cfg.margens ?? { esq: 0.7, dir: 0.7, cima: 0.75, baixo: 0.75 };
  const ps = [cfg.paisagem ? ' orientation="landscape"' : "", cfg.ajustarLargura ? ' fitToWidth="1" fitToHeight="0"' : ""].join("");
  return `<pageMargins left="${m.esq}" right="${m.dir}" top="${m.cima}" bottom="${m.baixo}" header="0.3" footer="0.3"/>${ps || cfg.papel ? `<pageSetup paperSize="${PAPEIS[cfg.papel ?? PAPEL_PADRAO].codigo}"${ps}/>` : ""}${xmlCabecalhoRodape(cfg)}`;
}

/** `headerFooter`: ímpares (odd), pares (even) e primeira página (first), na ordem que o Excel exige. */
function xmlCabecalhoRodape(cfg: NonNullable<Aba["impressao"]>): string {
  const t = (tag: string, v: string | undefined): string => (v ? `<${tag}>${escaparXml(v)}</${tag}>` : "");
  const corpo = t("oddHeader", cfg.cabecalho) + t("oddFooter", cfg.rodape) + (cfg.paresDiferentes ? t("evenHeader", cfg.cabecalhoPar) + t("evenFooter", cfg.rodapePar) : "") + (cfg.primeiraDiferente ? t("firstHeader", cfg.cabecalhoPrimeira) + t("firstFooter", cfg.rodapePrimeira) : "");
  if (!corpo && !cfg.primeiraDiferente && !cfg.paresDiferentes) return "";
  return `<headerFooter${cfg.paresDiferentes ? ' differentOddEven="1"' : ""}${cfg.primeiraDiferente ? ' differentFirst="1"' : ""}>${corpo}</headerFooter>`;
}

/** Nomes definidos; a área de impressão e as linhas repetidas também viram nomes do workbook. */
function xmlNomesDefinidos(p: Planilha, abas: Aba[]): string {
  const nomes: string[] = [];
  const nomeXml = (n: { nome: string; ref: string }, local?: number): string => `<definedName name="${escaparXml(n.nome)}"${local === undefined ? "" : ` localSheetId="${local}"`}>${escaparXml(n.ref)}</definedName>`;
  for (const n of p.nomes ?? []) nomes.push(nomeXml(n));
  abas.forEach((a, i) => {
    for (const n of a.nomes ?? []) nomes.push(nomeXml(n, i));
    const cfg = a.impressao;
    if (!cfg) return;
    const aba = `'${a.nome.slice(0, 31).replace(/'/g, "''")}'`;
    if (cfg.area) {
      const r = cfg.area;
      nomes.push(`<definedName name="_xlnm.Print_Area" localSheetId="${i}">${escaparXml(`${aba}!$${indiceParaColuna(r.c1)}$${r.l1 + 1}:$${indiceParaColuna(r.c2)}$${r.l2 + 1}`)}</definedName>`);
    }
    if (cfg.repetirLinhas) {
      nomes.push(`<definedName name="_xlnm.Print_Titles" localSheetId="${i}">${escaparXml(`${aba}!$${cfg.repetirLinhas.l1 + 1}:$${cfg.repetirLinhas.l2 + 1}`)}</definedName>`);
    }
  });
  return nomes.length ? `<definedNames>${nomes.join("")}</definedNames>` : "";
}
